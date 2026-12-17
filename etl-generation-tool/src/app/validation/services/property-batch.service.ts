import { Injectable, computed, inject, signal } from '@angular/core';
import { BrowserFileSystemBridge } from './browser-file-system-bridge';
import {
  buildingComplianceSlotKey,
  getBatchModuleReportSlots,
  getFileSlotsForModules,
  getAllModuleIds,
  getModuleDefinition,
  isMatrixOrComplianceSlot,
  moduleNeedsMatrix,
  propertyMatrixSlotKey,
} from './module-slot.registry';
import {
  extractPropertyCodeFromFileName,
  groupFilesByWorkbookIdentity,
  groupMatrixComplianceFiles,
  shouldShareMatrixAcrossProperties,
} from '../utils/property-matrix-import';
import { PropertyCodeExtractionService } from './property-code-extraction.service';
import { ValidationEngineService } from './validation-engine.service';
import { ResultAggregatorService } from './result-aggregator.service';
import { RuntimeFactoryService } from './runtime-factory.service';
import { ValidationOrchestratorService } from './validation-orchestrator.service';
import { ValidationPlatformService } from './validation-platform.service';
import type { ExportSelectedSheetsResult } from './macros/export-source-sheets.macro';
import type {
  BatchValidationProgress,
  BatchValidationResult,
  ExportScope,
  ModuleValidationResult,
  PropertyReadiness,
  PropertyValidationResult,
  UploadedFileMeta,
  ValidationJob,
  ValidationJobStatus,
  ValidationProperty,
  ValidationToolTab,
} from '../models/property-batch.models';
import { aggregatePropertyStatus, jobKey, runStatusToJobStatus } from '../utils/validation-job.utils';
import { REALPAGE_MODULE_SHEET_LAYOUTS, exportFileNameFor } from '../utils/module-sheet-layouts';
import { moduleSheetHasData } from '../utils/sheet-data.utils';
import type { OriginalCache } from '../utils/excel-export';
import { mapWithConcurrency } from '../utils/async-pool.utils';
import { randomId } from '../utils/random-id';
import {
  downloadBlobsSequential,
  ensureDirectoryWriteAccess,
  pickExportDirectory,
  propertyExportFolderName,
  writeBlobToPropertyFolder,
} from '../utils/folder-export';
import type { WorkbookRuntime } from './workbook-runtime';

const ACCEPTED_EXT = /\.(xlsx|xls|xlsm|csv)$/i;

function moduleSheetHasDataForRuntime(runtime: WorkbookRuntime, moduleId: string): boolean {
  const layout = REALPAGE_MODULE_SHEET_LAYOUTS.find((l) => l.moduleId === moduleId);
  if (!layout) {
    return false;
  }
  const ws = runtime.tryGetSheet(layout.sheetName);
  return !!ws && moduleSheetHasData(ws, moduleId);
}

@Injectable({ providedIn: 'root' })
export class PropertyBatchService {
  private readonly engine = inject(ValidationEngineService);
  private readonly aggregator = inject(ResultAggregatorService);
  private readonly runtimeFactory = inject(RuntimeFactoryService);
  private readonly orchestrator = inject(ValidationOrchestratorService);
  private readonly platformService = inject(ValidationPlatformService);
  private readonly propertyCodes = inject(PropertyCodeExtractionService);

  readonly properties = signal<ValidationProperty[]>([]);
  readonly activeTab = signal<ValidationToolTab>('setup');
  readonly batchResult = signal<BatchValidationResult | null>(null);
  readonly exportBusy = signal(false);
  readonly exportStatus = signal<string | null>(null);
  /** Latest result per property+module job (merged on re-run). */
  readonly jobResults = signal<Record<string, ModuleValidationResult>>({});
  readonly progress = signal<BatchValidationProgress>({
    phase: 'idle',
    overallPercent: 0,
    propertyStatuses: {},
    jobStatuses: {},
    jobsTotal: 0,
    jobsCompleted: 0,
  });
  readonly globalModuleSelection = signal<string[]>(getAllModuleIds(this.platformService.platformId()));
  /** In-memory workbook after validation — one per property (same grids as single-property Results). */
  private readonly propertyRuntimes = new Map<string, WorkbookRuntime>();
  readonly showReview = signal(false);
  readonly moduleSearch = signal('');
  /** Last module validated from Setup (used when opening Results). */
  readonly lastValidatedModuleId = signal<string | null>(null);
  /** Pending Step 1 picks before / during auto-import. */
  readonly stage1MatrixFiles = signal<File[]>([]);
  readonly stage1ComplianceFiles = signal<File[]>([]);
  readonly stage1OptionalFile = signal<File | null>(null);

  /** When a module report file was added (display only, e.g. "Uploaded 2 mins ago"). */
  readonly fileUploadedAt = new WeakMap<File, number>();

  /** When the Data Setup files were last changed (display only, e.g. "Last upload"). */
  readonly stage1UpdatedAt = signal<number | null>(null);

  updateStage1PendingFiles(matrix: File[], compliance: File[]): void {
    this.stage1MatrixFiles.set(matrix);
    this.stage1ComplianceFiles.set(compliance);
    this.stage1UpdatedAt.set(matrix.length || compliance.length ? Date.now() : null);
  }

  updateStage1OptionalFile(file: File | null): void {
    this.stage1OptionalFile.set(file);
  }

  readonly pendingJobs = computed(() => this.buildJobList());

  readonly batchSummary = computed(() => {
    const jobs = this.pendingJobs();
    const runnable = jobs.filter((j) => j.status === 'READY' || j.status === 'QUEUED');
    const blocked = jobs.filter((j) => j.status === 'BLOCKED');
    const propertyIds = new Set(jobs.map((j) => j.propertyId));
    const moduleIds = new Set(jobs.map((j) => j.moduleId));
    return {
      propertyCount: propertyIds.size,
      moduleCount: moduleIds.size,
      jobCount: jobs.length,
      runnableJobs: runnable.length,
      blockedJobs: blocked.length,
      blockedDetails: blocked.map((j) => `${j.propertyName} — ${j.moduleLabel}`),
      canRun: runnable.length > 0,
    };
  });

  updatePropertyCode(propertyId: string, code: string): void {
    const trimmed = code.trim();
    this.properties.update((list) =>
      list.map((p) => (p.id === propertyId ? { ...p, code: trimmed || undefined } : p)),
    );
  }

  addProperty(name: string, code?: string): ValidationProperty {
    const property: ValidationProperty = {
      id: randomId(),
      name: name.trim() || `Property ${this.properties().length + 1}`,
      code,
      createdAt: Date.now(),
      selectedModuleIds: [...this.globalModuleSelection()],
      uploads: {},
    };
    this.properties.update((list) => [...list, property]);
    return property;
  }

  /**
   * Bulk-import properties from matrix / compliance workbooks.
   * Property code is taken from each filename; files are assigned to matrix and compliance folder slots.
   */
  async importPropertiesFromMatrixCompliance(
    files: File[],
  ): Promise<{ created: number; updated: number; messages: string[] }> {
    const groups = groupMatrixComplianceFiles(files);
    const messages: string[] = [];
    let created = 0;
    let updated = 0;
    const matrixKey = propertyMatrixSlotKey();
    const complianceKey = buildingComplianceSlotKey();

    for (const group of groups) {
      let prop = this.properties().find(
        (p) => (p.code ?? p.name).toLowerCase() === group.code.toLowerCase(),
      );
      if (!prop) {
        prop = this.addProperty(group.displayName, group.code);
        created += 1;
        messages.push(`Added property ${group.code}.`);
      } else {
        updated += 1;
        if (!prop.code) {
          this.updatePropertyCode(prop.id, group.code);
        }
      }
      if (group.matrixFiles.length) {
        await this.setSlotUpload(prop.id, matrixKey, group.matrixFiles, 'folder');
      }
      if (group.complianceFiles.length) {
        await this.setSlotUpload(prop.id, complianceKey, group.complianceFiles, 'folder');
      }
      for (const unknown of group.unknownFiles) {
        const kind = group.matrixFiles.length === 0 ? matrixKey : complianceKey;
        const existing = prop.uploads[kind];
        const list = Array.isArray(existing) ? [...existing.map((m) => m.file), unknown] : [unknown];
        await this.setSlotUpload(prop.id, kind, list, 'folder');
      }
    }

    if (groups.length === 0) {
      messages.push('No Excel files (.xlsx, .xls, .xlsm, .csv) were recognized.');
    }
    return { created, updated, messages };
  }

  /**
   * Import from separate matrix and compliance folder picks (multi-property batch).
   * Property code is parsed from each workbook file name; codes are matched across both folders.
   */
  async importFromMatrixAndComplianceFolders(
    matrixFiles: File[],
    complianceFiles: File[],
  ): Promise<{ created: number; updated: number; messages: string[] }> {
    const matrixByCode = await groupFilesByWorkbookIdentity(matrixFiles, (file) =>
      this.propertyCodes.resolveWorkbookIdentity(file, 'matrix'),
    );
    const complianceByCode = await groupFilesByWorkbookIdentity(complianceFiles, (file) =>
      this.propertyCodes.resolveWorkbookIdentity(file, 'compliance'),
    );
    const keys = new Set([...matrixByCode.keys(), ...complianceByCode.keys()]);
    const messages: string[] = [];
    let created = 0;
    let updated = 0;
    const matrixKey = propertyMatrixSlotKey();
    const complianceKey = buildingComplianceSlotKey();

    if (keys.size === 0) {
      messages.push('No Excel files found. Browse and select matrix and/or compliance workbooks.');
      return { created, updated, messages };
    }

    for (const key of keys) {
      const matrixGroup = matrixByCode.get(key);
      const complianceGroup = complianceByCode.get(key);
      const voyagerCode =
        matrixGroup?.voyagerCode ?? complianceGroup?.voyagerCode ?? key;
      const displayName =
        complianceGroup?.displayName ?? matrixGroup?.displayName ?? voyagerCode;
      const matrix = matrixGroup?.files ?? [];
      const compliance = complianceGroup?.files ?? [];

      let prop = this.properties().find(
        (p) => (p.code ?? p.name).toLowerCase() === key,
      );
      if (!prop) {
        prop = this.addProperty(displayName, voyagerCode);
        created += 1;
        messages.push(`Added ${displayName} (${voyagerCode}).`);
      } else {
        updated += 1;
        this.updatePropertyCode(prop.id, voyagerCode);
        this.properties.update((list) =>
          list.map((p) => (p.id === prop!.id ? { ...p, name: displayName } : p)),
        );
      }
      if (matrix.length) {
        await this.setSlotUpload(prop.id, matrixKey, matrix, 'folder');
      }
      if (compliance.length) {
        await this.setSlotUpload(prop.id, complianceKey, compliance, 'folder');
      }
    }

    if (shouldShareMatrixAcrossProperties(matrixFiles) && matrixFiles.length > 0) {
      for (const prop of this.properties()) {
        if (!prop.uploads[matrixKey]) {
          await this.setSlotUpload(prop.id, matrixKey, matrixFiles, 'folder');
        }
      }
      messages.push(
        `Shared property matrix (${matrixFiles.length} file(s)) linked to all ${this.properties().length} properties.`,
      );
      this.pruneMatrixOnlyProperties(complianceKey, matrixKey);
    }

    this.syncSharedUploadsForAllProperties();

    return { created, updated, messages };
  }

  /** Copy Step 1 matrix/compliance uploads onto every module slot that expects them. */
  syncSharedUploadsForAllProperties(): void {
    this.properties.update((list) => list.map((p) => this.applySharedMatrixComplianceUploads(p)));
  }

  syncSharedUploadsForProperty(propertyId: string): void {
    this.properties.update((list) =>
      list.map((p) => (p.id === propertyId ? this.applySharedMatrixComplianceUploads(p) : p)),
    );
  }

  private applySharedMatrixComplianceUploads(property: ValidationProperty): ValidationProperty {
    const platformId = this.platformService.platformId();
    const matrixKey = propertyMatrixSlotKey();
    const complianceKey = buildingComplianceSlotKey();
    const matrix = property.uploads[matrixKey];
    const compliance = property.uploads[complianceKey];
    if (!matrix && !compliance) {
      return property;
    }

    const uploads = { ...property.uploads };
    const slots = getFileSlotsForModules(getAllModuleIds(platformId), platformId);

    for (const slot of slots) {
      if (!isMatrixOrComplianceSlot(slot)) {
        continue;
      }
      if (slot.slotKey === matrixKey || slot.slotKey === complianceKey) {
        continue;
      }
      const label = slot.label.toLowerCase();
      if (label.includes('matrix') && matrix) {
        uploads[slot.slotKey] = matrix;
        continue;
      }
      if (label.includes('compliance') || label.includes('complaince')) {
        if (!compliance) {
          continue;
        }
        if (slot.kind === 'folder') {
          uploads[slot.slotKey] = compliance;
        } else {
          const meta = Array.isArray(compliance)
            ? compliance.find((f) => f.valid) ?? compliance[0]
            : compliance;
          if (meta) {
            uploads[slot.slotKey] = meta;
          }
        }
      }
    }

    return { ...property, uploads };
  }

  /** Drop rows created only from a portfolio matrix file with no compliance workbook. */
  private pruneMatrixOnlyProperties(complianceKey: string, matrixKey: string): void {
    this.properties.update((list) =>
      list.filter((p) => {
        const hasCompliance = !!p.uploads[complianceKey];
        const hasMatrix = !!p.uploads[matrixKey];
        return !(hasMatrix && !hasCompliance);
      }),
    );
  }

  removeProperty(id: string): void {
    this.properties.update((list) => list.filter((p) => p.id !== id));
    this.jobResults.update((map) => {
      const next = { ...map };
      for (const key of Object.keys(next)) {
        if (key.startsWith(`${id}::`)) {
          delete next[key];
        }
      }
      return next;
    });
    this.rebuildBatchFromJobResults();
  }

  duplicateProperty(id: string): void {
    const source = this.properties().find((p) => p.id === id);
    if (!source) {
      return;
    }
    const copy: ValidationProperty = {
      ...source,
      id: randomId(),
      name: `${source.name} (copy)`,
      createdAt: Date.now(),
      uploads: structuredClone(source.uploads),
    };
    this.properties.update((list) => [...list, copy]);
  }

  updatePropertyModules(propertyId: string, moduleIds: string[]): void {
    this.properties.update((list) =>
      list.map((p) => (p.id === propertyId ? { ...p, selectedModuleIds: [...moduleIds] } : p)),
    );
  }

  toggleModuleForProperty(propertyId: string, moduleId: string, selected: boolean): void {
    const property = this.properties().find((p) => p.id === propertyId);
    if (!property) {
      return;
    }
    const set = new Set(property.selectedModuleIds);
    if (selected) {
      set.add(moduleId);
    } else {
      set.delete(moduleId);
    }
    this.updatePropertyModules(propertyId, [...set]);
  }

  toggleModuleForAllProperties(moduleId: string, selected: boolean): void {
    this.properties.update((list) =>
      list.map((p) => {
        const set = new Set(p.selectedModuleIds);
        if (selected) {
          set.add(moduleId);
        } else {
          set.delete(moduleId);
        }
        return { ...p, selectedModuleIds: [...set] };
      }),
    );
  }

  selectAllModulesForProperty(propertyId: string): void {
    this.updatePropertyModules(propertyId, getAllModuleIds(this.platformService.platformId()));
  }

  clearModulesForProperty(propertyId: string): void {
    this.updatePropertyModules(propertyId, []);
  }

  selectAllModules(): void {
    const ids = getAllModuleIds(this.platformService.platformId());
    this.globalModuleSelection.set(ids);
    this.properties.update((list) => list.map((p) => ({ ...p, selectedModuleIds: [...ids] })));
  }

  /** Call when the header platform changes so templates and module lists stay aligned. */
  onPlatformChanged(): void {
    this.propertyRuntimes.clear();
    this.globalModuleSelection.set(getAllModuleIds(this.platformService.platformId()));
  }

  getPropertyRuntime(propertyId: string): WorkbookRuntime | null {
    return this.propertyRuntimes.get(propertyId) ?? null;
  }

  /**
   * Restore the in-memory workbook when job results exist but the runtime was discarded
   * (e.g. after navigating setup modules). Re-runs only modules that no longer have sheet data.
   */
  async ensurePropertyRuntimeForView(propertyId: string): Promise<WorkbookRuntime | null> {
    const property = this.properties().find((p) => p.id === propertyId);
    if (!property) {
      return null;
    }

    const moduleIds = this.validatedModuleIdsForProperty(propertyId);
    if (moduleIds.length === 0) {
      return this.getPropertyRuntime(propertyId);
    }

    const fs = new BrowserFileSystemBridge();
    let runtime = this.propertyRuntimes.get(propertyId);
    if (!runtime) {
      runtime = await this.ensurePropertyRuntime(property, fs, moduleIds);
    }

    const wireModuleIds = [
      ...new Set([
        ...property.selectedModuleIds,
        ...moduleIds,
        ...this.validatedModuleIdsForProperty(propertyId),
      ]),
    ];
    // Skip re-parsing every upload when the runtime already holds these exact files (view / export
    // are called repeatedly for the same property).
    if (!this.runtimeFactory.uploadsAlreadyWired(property, runtime, wireModuleIds)) {
      await this.runtimeFactory.wirePropertyUploads(property, runtime, wireModuleIds, fs);
    }

    for (const moduleId of moduleIds) {
      if (moduleSheetHasDataForRuntime(runtime, moduleId)) {
        continue;
      }
      if (!this.computeModuleReadiness(property, moduleId).canRun) {
        continue;
      }
      await this.engine.runSingleModule(runtime, property, moduleId);
    }

    return runtime;
  }

  modulesWithDataForProperty(propertyId: string): string[] {
    const rt = this.propertyRuntimes.get(propertyId);
    if (!rt) {
      return [];
    }
    return REALPAGE_MODULE_SHEET_LAYOUTS.filter((l) => moduleSheetHasDataForRuntime(rt, l.moduleId)).map(
      (l) => l.moduleId,
    );
  }

  /** Modules that have been validated (job history) and/or still have rows on the in-memory workbook. */
  validatedModuleIdsForProperty(propertyId: string): string[] {
    const platformId = this.platformService.platformId();
    const fromJobs = getAllModuleIds(platformId).filter((id) => {
      const result = this.jobResults()[jobKey(propertyId, id)];
      return (
        result &&
        result.status !== 'not_run' &&
        result.status !== 'blocked' &&
        result.status !== 'skipped'
      );
    });
    const fromSheets = this.modulesWithDataForProperty(propertyId);
    const merged = [...new Set([...fromJobs, ...fromSheets])];
    if (merged.length > 0) {
      return merged;
    }
    const property = this.properties().find((p) => p.id === propertyId);
    return property?.selectedModuleIds ?? [];
  }

  private moduleHasSheetData(runtime: WorkbookRuntime, moduleId: string): boolean {
    return moduleSheetHasDataForRuntime(runtime, moduleId);
  }

  /** One workbook per property until clear — each validated module adds to the same runtime. */
  private async ensurePropertyRuntime(
    property: ValidationProperty,
    fs: BrowserFileSystemBridge,
    extraModuleIds: string[] = [],
  ): Promise<WorkbookRuntime> {
    const platformId = this.platformService.platformId();
    const slotModuleIds = [
      ...new Set([
        ...(property.selectedModuleIds.length > 0
          ? property.selectedModuleIds
          : getAllModuleIds(platformId)),
        ...extraModuleIds,
      ]),
    ];

    const cached = this.propertyRuntimes.get(property.id);
    if (cached) {
      await this.runtimeFactory.wirePropertyUploads(property, cached, slotModuleIds, fs);
      return cached;
    }

    const runtime = await this.runtimeFactory.createRuntimeForProperty(property, fs, {
      activeModuleIds: slotModuleIds,
      platformId,
    });
    this.propertyRuntimes.set(property.id, runtime);
    return runtime;
  }

  clearModuleSelection(): void {
    this.globalModuleSelection.set([]);
    this.properties.update((list) => list.map((p) => ({ ...p, selectedModuleIds: [] })));
  }

  async setSlotUpload(
    propertyId: string,
    slotKey: string,
    files: File[],
    kind: 'file' | 'folder',
  ): Promise<void> {
    const validated = files.map((file) => this.validateFile(file));
    this.properties.update((list) =>
      list.map((p) => {
        if (p.id !== propertyId) {
          return p;
        }
        const uploads = { ...p.uploads };
        if (kind === 'folder') {
          uploads[slotKey] = validated;
        } else {
          uploads[slotKey] = validated[0]!;
        }
        if (!uploads[slotKey]) {
          delete uploads[slotKey];
        }
        const next = { ...p, uploads };
        return this.applySharedMatrixComplianceUploads(next);
      }),
    );
    this.propertyRuntimes.delete(propertyId);
  }

  clearSlot(propertyId: string, slotKey: string): void {
    this.properties.update((list) =>
      list.map((p) => {
        if (p.id !== propertyId) {
          return p;
        }
        const uploads = { ...p.uploads };
        delete uploads[slotKey];
        return { ...p, uploads };
      }),
    );
  }

  computeReadiness(property: ValidationProperty, moduleIds = property.selectedModuleIds): PropertyReadiness {
    return this.computeReadinessForModules(property, moduleIds);
  }

  computeModuleReadiness(property: ValidationProperty, moduleId: string): PropertyReadiness {
    return this.computeReadinessForModules(property, [moduleId]);
  }

  getJobDisplayStatus(propertyId: string, moduleId: string): ValidationJobStatus {
    const property = this.properties().find((p) => p.id === propertyId);
    if (!property || !property.selectedModuleIds.includes(moduleId)) {
      return 'NOT_SELECTED';
    }
    const key = jobKey(propertyId, moduleId);
    const prog = this.progress();
    if (prog.jobStatuses[key] === 'RUNNING') {
      return 'RUNNING';
    }
    const stored = this.jobResults()[key];
    if (stored) {
      return runStatusToJobStatus(stored.status);
    }
    const readiness = this.computeModuleReadiness(property, moduleId);
    return readiness.canRun ? 'READY' : 'BLOCKED';
  }

  buildJobList(propertyIds?: string[]): ValidationJob[] {
    const props = this.properties().filter((p) => !propertyIds || propertyIds.includes(p.id));
    const jobs: ValidationJob[] = [];
    for (const property of props) {
      for (const moduleId of property.selectedModuleIds) {
        const mod = getModuleDefinition(moduleId, this.platformService.platformId());
        jobs.push({
          propertyId: property.id,
          propertyName: property.name,
          moduleId,
          moduleLabel: mod?.label ?? moduleId,
          status: this.getJobDisplayStatus(property.id, moduleId),
        });
      }
    }
    return jobs;
  }

  async runModuleJob(propertyId: string, moduleId: string): Promise<void> {
    await this.runJobs([{ propertyId, moduleId }]);
  }

  /** Run one module across every property in the batch (current Setup sidebar module). */
  async runModuleForAllProperties(moduleId: string): Promise<BatchValidationResult> {
    this.syncSharedUploadsForAllProperties();
    const jobs = this.properties().map((p) => ({ propertyId: p.id, moduleId }));
    const result = await this.runJobs(jobs);
    this.lastValidatedModuleId.set(moduleId);
    return result;
  }

  setLastValidatedModuleId(moduleId: string): void {
    this.lastValidatedModuleId.set(moduleId);
  }

  /**
   * Assign report file(s) to properties by code in the file name (multi-property batch upload).
   */
  async distributeModuleReportFiles(
    moduleId: string,
    slotKey: string,
    files: File[],
  ): Promise<{ assigned: number; unmatched: string[] }> {
    const slot = getBatchModuleReportSlots(moduleId, this.platformService.platformId()).find(
      (s) => s.slotKey === slotKey,
    );
    const kind = slot?.kind ?? 'file';
    const props = this.properties();
    const unmatched: string[] = [];
    let assigned = 0;

    if (props.length === 1) {
      const prop = props[0]!;
      if (files.length === 1) {
        await this.setSlotUpload(prop.id, slotKey, files, kind);
      } else if (kind === 'folder') {
        await this.setSlotUpload(prop.id, slotKey, files, 'folder');
      } else {
        await this.setSlotUpload(prop.id, slotKey, [files[0]!], 'file');
        for (let i = 1; i < files.length; i++) {
          unmatched.push(files[i]!.name);
        }
      }
      return { assigned: 1, unmatched };
    }

    for (const file of files) {
      const prop = this.findPropertyForReportFile(file);
      if (!prop) {
        unmatched.push(file.name);
        continue;
      }
      await this.setSlotUpload(prop.id, slotKey, [file], kind === 'folder' ? 'folder' : 'file');
      assigned += 1;
    }

    return { assigned, unmatched };
  }

  private findPropertyForReportFile(file: File): ValidationProperty | undefined {
    const props = this.properties();
    const token = extractPropertyCodeFromFileName(file.name).toLowerCase();
    const lowerName = file.name.toLowerCase();

    for (const p of props) {
      const code = (p.code ?? '').toLowerCase();
      const name = p.name.toLowerCase();
      if (code && (code === token || lowerName.includes(code))) {
        return p;
      }
      if (name && (name === token || lowerName.includes(name.replace(/\s+/g, '')))) {
        return p;
      }
    }

    if (props.length === 1) {
      return props[0];
    }
    return undefined;
  }

  async runPropertyJobs(propertyId: string): Promise<void> {
    const property = this.properties().find((p) => p.id === propertyId);
    if (!property) {
      return;
    }
    const jobs = property.selectedModuleIds.map((moduleId) => ({ propertyId, moduleId }));
    await this.runJobs(jobs);
  }

  async runBulkValidation(propertyIds?: string[]): Promise<BatchValidationResult> {
    const all = this.buildJobList(propertyIds);
    const ready = all.filter((j) => j.status === 'READY');
    const blocked = all.filter((j) => j.status === 'BLOCKED');
    const jobs = [
      ...ready.map((j) => ({ propertyId: j.propertyId, moduleId: j.moduleId })),
      ...blocked.map((j) => ({ propertyId: j.propertyId, moduleId: j.moduleId })),
    ];
    return this.runJobs(jobs);
  }

  /** @deprecated use runBulkValidation */
  async runBatch(propertyIds?: string[]): Promise<BatchValidationResult> {
    return this.runBulkValidation(propertyIds);
  }

  async runJobs(jobs: { propertyId: string; moduleId: string }[]): Promise<BatchValidationResult> {
    const platform = this.platformService.platform();
    if (!platform.templateReady) {
      throw new Error(`Workbook template is not ready for ${platform.label}.`);
    }
    const batchId = randomId();
    const startedAt = new Date();
    let blockedJobs = 0;
    const jobStatuses: Record<string, ValidationJobStatus> = {};

    this.progress.set({
      phase: 'preparing',
      overallPercent: 0,
      propertyStatuses: {},
      jobStatuses: {},
      jobsTotal: jobs.length,
      jobsCompleted: 0,
    });
    this.activeTab.set('validation');

    const fs = new BrowserFileSystemBridge();
    let completed = 0;

    for (const { propertyId, moduleId } of jobs) {
      const property = this.properties().find((p) => p.id === propertyId);
      if (!property) {
        continue;
      }
      const key = jobKey(propertyId, moduleId);
      const readiness = this.computeModuleReadiness(property, moduleId);

      if (!readiness.canRun) {
        blockedJobs += 1;
        const blockedResult: ModuleValidationResult = {
          moduleId,
          moduleLabel: getModuleDefinition(moduleId, this.platformService.platformId())?.label ?? moduleId,
          status: 'blocked',
          messages: readiness.missingSlots.map((label, i) => ({
            ruleId: `${moduleId}-missing-${i}`,
            ruleLabel: label,
            status: 'error',
            message: `Missing required file: ${label}`,
          })),
          passedChecks: 0,
          warningChecks: 0,
          errorChecks: readiness.missingSlots.length || 1,
          durationMs: 0,
          ranAt: new Date(),
        };
        this.mergeJobResult(key, blockedResult);
        jobStatuses[key] = 'BLOCKED';
        completed += 1;
        this.progress.update((p) => ({
          ...p,
          jobsCompleted: completed,
          overallPercent: Math.round((completed / jobs.length) * 100),
          jobStatuses: { ...jobStatuses },
        }));
        continue;
      }

      jobStatuses[key] = 'RUNNING';
      this.progress.update((p) => ({
        ...p,
        phase: 'running',
        currentPropertyId: propertyId,
        currentModuleId: moduleId,
        currentJobKey: key,
        jobStatuses: { ...jobStatuses },
      }));

      try {
        const runtime = await this.ensurePropertyRuntime(property, fs, [moduleId]);
        const result = await this.engine.runSingleModule(runtime, property, moduleId);
        this.mergeJobResult(key, { ...result, ranAt: new Date() });
        jobStatuses[key] = runStatusToJobStatus(result.status);
      } catch (e) {
        const fail: ModuleValidationResult = {
          moduleId,
          moduleLabel: getModuleDefinition(moduleId, this.platformService.platformId())?.label ?? moduleId,
          status: 'error',
          messages: [
            {
              ruleId: `${moduleId}-exception`,
              ruleLabel: 'Execution error',
              status: 'error',
              message: e instanceof Error ? e.message : String(e),
            },
          ],
          passedChecks: 0,
          warningChecks: 0,
          errorChecks: 1,
          durationMs: 0,
          ranAt: new Date(),
        };
        this.mergeJobResult(key, fail);
        jobStatuses[key] = 'FAILED';
      }

      completed += 1;
      this.progress.update((p) => ({
        ...p,
        jobsCompleted: completed,
        overallPercent: Math.round((completed / jobs.length) * 100),
        jobStatuses: { ...jobStatuses },
      }));
    }

    const batch = this.rebuildBatchFromJobResults(batchId, startedAt, new Date(), blockedJobs, jobs.length);
    this.progress.set({
      phase: 'complete',
      overallPercent: 100,
      propertyStatuses: {},
      jobStatuses,
      jobsTotal: jobs.length,
      jobsCompleted: completed,
    });
    this.activeTab.set('results');
    return batch;
  }

  mergeJobResult(key: string, result: ModuleValidationResult): void {
    this.jobResults.update((map) => ({ ...map, [key]: result }));
    this.rebuildBatchFromJobResults();
  }

  /** Re-score module job status from the live workbook after inline grid edits. */
  refreshJobResultFromRuntime(propertyId: string, moduleId: string): void {
    const runtime = this.getPropertyRuntime(propertyId);
    if (!runtime) {
      return;
    }
    const key = jobKey(propertyId, moduleId);
    const prev = this.jobResults()[key];
    const messages = (prev?.messages ?? []).filter((m) => m.status !== 'error');
    const scraped = this.aggregator.scrapeModuleResults(runtime, moduleId, messages);
    const result: ModuleValidationResult = {
      moduleId,
      moduleLabel:
        getModuleDefinition(moduleId, this.platformService.platformId())?.label ?? moduleId,
      ...scraped,
      durationMs: prev?.durationMs ?? 0,
      ranAt: prev?.ranAt ?? new Date(),
    };
    this.mergeJobResult(key, result);
  }

  /** Refresh summary/status for every module with live sheet data (after cross-module edits). */
  refreshAllJobResultsFromRuntime(propertyId: string): void {
    const runtime = this.getPropertyRuntime(propertyId);
    if (!runtime) {
      return;
    }
    const seen = new Set<string>();
    for (const layout of REALPAGE_MODULE_SHEET_LAYOUTS) {
      if (!moduleSheetHasDataForRuntime(runtime, layout.moduleId)) {
        continue;
      }
      if (seen.has(layout.moduleId)) {
        continue;
      }
      seen.add(layout.moduleId);
      this.refreshJobResultFromRuntime(propertyId, layout.moduleId);
    }
  }

  /** Modules to export: selected ∩ validated, or all validated when none selected. */
  modulesToExportForProperty(propertyId: string): string[] {
    const property = this.properties().find((p) => p.id === propertyId);
    const validated = this.validatedModuleIdsForProperty(propertyId);
    const selected = property?.selectedModuleIds ?? [];
    if (selected.length === 0) {
      return validated;
    }
    const picked = selected.filter((id) => validated.includes(id));
    return picked.length > 0 ? picked : validated;
  }

  rebuildBatchFromJobResults(
    batchId?: string,
    startedAt?: Date,
    completedAt?: Date,
    blockedJobs = 0,
    totalJobs = 0,
  ): BatchValidationResult {
    const prev = this.batchResult();
    const id = batchId ?? prev?.batchId ?? randomId();
    const start = startedAt ?? prev?.startedAt ?? new Date();
    const end = completedAt ?? new Date();
    const jobMap = this.jobResults();
    const properties: PropertyValidationResult[] = [];

    for (const property of this.properties()) {
      const modules: ModuleValidationResult[] = [];
      for (const moduleId of getAllModuleIds(this.platformService.platformId())) {
        const key = jobKey(property.id, moduleId);
        const stored = jobMap[key];
        if (stored) {
          modules.push(stored);
        } else if (property.selectedModuleIds.includes(moduleId)) {
          modules.push({
            moduleId,
            moduleLabel: getModuleDefinition(moduleId, this.platformService.platformId())?.label ?? moduleId,
            status: 'not_run',
            messages: [],
            passedChecks: 0,
            warningChecks: 0,
            errorChecks: 0,
            durationMs: 0,
          });
        }
      }
      const ranModules = modules.filter((m) => m.status !== 'not_run');
      if (ranModules.length === 0 && property.selectedModuleIds.length === 0) {
        continue;
      }
      properties.push({
        propertyId: property.id,
        propertyName: property.name,
        overallStatus: aggregatePropertyStatus(ranModules),
        modules: ranModules,
        passedChecks: ranModules.reduce((s, m) => s + m.passedChecks, 0),
        warningChecks: ranModules.reduce((s, m) => s + m.warningChecks, 0),
        errorChecks: ranModules.reduce((s, m) => s + m.errorChecks, 0),
      });
    }

    const batch = this.aggregator.buildBatchSummary(id, start, end, properties);
    const enriched: BatchValidationResult = {
      ...batch,
      blockedJobs: blockedJobs || prev?.blockedJobs || 0,
      totalJobs: totalJobs || prev?.totalJobs || Object.keys(jobMap).length,
    };
    this.batchResult.set(enriched);
    return enriched;
  }

  getPropertyStatus(property: ValidationProperty): string {
    const batch = this.batchResult();
    const result = batch?.properties.find((p) => p.propertyId === property.id);
    if (result && result.overallStatus !== 'not_run') {
      return result.overallStatus.toUpperCase();
    }
    if (property.selectedModuleIds.length === 0) {
      return 'No modules';
    }
    const readiness = this.computeReadiness(property);
    return readiness.canRun ? 'Ready' : 'Missing files';
  }

  clearAllData(): void {
    this.properties.set([]);
    this.stage1MatrixFiles.set([]);
    this.stage1ComplianceFiles.set([]);
    this.stage1OptionalFile.set(null);
    this.stage1UpdatedAt.set(null);
    this.jobResults.set({});
    this.propertyRuntimes.clear();
    this.batchResult.set(null);
    this.progress.set({
      phase: 'idle',
      overallPercent: 0,
      propertyStatuses: {},
      jobStatuses: {},
      jobsTotal: 0,
      jobsCompleted: 0,
    });
  }

  /** Clears validation results and in-memory workbooks; keeps properties and uploaded files. */
  clearValidationResults(): void {
    this.jobResults.set({});
    this.propertyRuntimes.clear();
    this.batchResult.set(null);
    this.progress.set({
      phase: 'idle',
      overallPercent: 0,
      propertyStatuses: {},
      jobStatuses: {},
      jobsTotal: 0,
      jobsCompleted: 0,
    });
  }

  exportResultsCsv(scope: ExportScope = 'batch', propertyId?: string, moduleId?: string): Blob {
    const batch = this.batchResult();
    const lines = ['Property,Module,Status,Rule,Message'];
    const jobMap = this.jobResults();

    const emit = (propName: string, mod: ModuleValidationResult) => {
      for (const msg of mod.messages) {
        lines.push(
          [propName, mod.moduleLabel, mod.status, msg.ruleLabel, `"${msg.message.replace(/"/g, '""')}"`].join(','),
        );
      }
      if (mod.messages.length === 0) {
        lines.push([propName, mod.moduleLabel, mod.status, 'Summary', `Passed ${mod.passedChecks}`].join(','));
      }
    };

    if (scope === 'module' && propertyId && moduleId) {
      const p = this.properties().find((x) => x.id === propertyId);
      const mod = jobMap[jobKey(propertyId, moduleId)];
      if (p && mod) {
        emit(p.name, mod);
      }
    } else if (scope === 'property' && propertyId) {
      const p = this.properties().find((x) => x.id === propertyId);
      if (p) {
        for (const mid of p.selectedModuleIds) {
          const mod = jobMap[jobKey(propertyId, mid)];
          if (mod) {
            emit(p.name, mod);
          }
        }
      }
    } else if (batch) {
      for (const prop of batch.properties) {
        for (const mod of prop.modules) {
          emit(prop.propertyName, mod);
        }
      }
    }

    return new Blob([lines.join('\n')], { type: 'text/csv' });
  }

  /**
   * Builds the same .xlsx export as the Excel macro (validation result sheets + Compliance/Voyager sources).
   * Replays validated modules on an in-memory workbook so grids match the finalized template.
   */
  async exportPropertyModules(
    propertyId: string,
    moduleIds: string[],
    sharedCache?: OriginalCache,
  ): Promise<ExportSelectedSheetsResult> {
    const property = this.properties().find((p) => p.id === propertyId);
    if (!property || moduleIds.length === 0) {
      return {
        ok: false,
        message: 'Run validation for this property and module before exporting.',
      };
    }

    this.exportBusy.set(true);
    this.exportStatus.set('Preparing export…');
    try {
      const runtime = await this.ensurePropertyRuntimeForView(propertyId);
      if (!runtime) {
        return {
          ok: false,
          message: 'Run validation for this property and module before exporting.',
        };
      }

      this.exportStatus.set('Refreshing validation before export…');
      const refreshed = await this.revalidateModulesForExport(runtime, property, moduleIds);
      if (!refreshed.ok) {
        return refreshed;
      }

      return await this.safeExportForModuleIds(runtime, moduleIds, sharedCache);
    } finally {
      this.exportBusy.set(false);
      this.exportStatus.set(null);
    }
  }

  async exportPropertyWorkbook(propertyId: string): Promise<ExportSelectedSheetsResult> {
    const property = this.properties().find((p) => p.id === propertyId);
    if (!property) {
      return { ok: false, message: 'Property not found.' };
    }

    const moduleIds = this.modulesToExportForProperty(propertyId);
    if (moduleIds.length === 0) {
      return {
        ok: false,
        message: 'No validated modules yet. Run validation before exporting.',
      };
    }

    const runtime = await this.preparePropertyRuntimeForExport(propertyId, property, moduleIds);
    const refreshed = await this.revalidateModulesForExport(runtime, property, moduleIds);
    if (!refreshed.ok) {
      return refreshed;
    }
    return this.safeExportForModuleIds(runtime, moduleIds);
  }

  /** Never throws: export failures come back as `{ ok: false, message }` so the UI always reports them. */
  private async safeExportForModuleIds(
    runtime: WorkbookRuntime,
    moduleIds: string[],
    sharedCache?: OriginalCache,
  ): Promise<ExportSelectedSheetsResult> {
    try {
      return await this.orchestrator.exportForModuleIds(runtime, moduleIds, sharedCache);
    } catch (e) {
      console.error('[Export] workbook generation failed', moduleIds, e);
      return {
        ok: false,
        message: `Export failed: ${e instanceof Error ? e.message : String(e)}`,
      };
    }
  }

  /**
   * One workbook file per validated module under `{propertyCode}/` (e.g. b09/BuildingValidationReport.xlsx).
   */
  async exportPropertyModuleFiles(
    propertyId: string,
    root: Awaited<ReturnType<typeof pickExportDirectory>>,
  ): Promise<
    | { ok: true; fileCount: number; warnings?: string[] }
    | { ok: false; message: string }
  > {
    const property = this.properties().find((p) => p.id === propertyId);
    if (!property) {
      return { ok: false, message: 'Property not found.' };
    }

    if (root) {
      const allowed = await ensureDirectoryWriteAccess(root);
      if (!allowed) {
        return { ok: false, message: 'Write access to the selected folder was denied.' };
      }
    }

    const moduleIds = this.modulesToExportForProperty(propertyId);
    if (moduleIds.length === 0) {
      return { ok: false, message: 'No validated modules yet. Run validation before exporting.' };
    }

    const runtime = await this.preparePropertyRuntimeForExport(propertyId, property, moduleIds);
    const refreshed = await this.revalidateModulesForExport(runtime, property, moduleIds);
    if (!refreshed.ok) {
      return refreshed;
    }

    const sharedCache: OriginalCache = new Map();
    const folder = propertyExportFolderName(property);

    // Each module is generated, then (folder mode) written straight to disk so only a couple of
    // workbooks are ever held in memory. One failing module never aborts the others.
    const exports = await mapWithConcurrency(moduleIds, 2, async (moduleId) => {
      const layout = REALPAGE_MODULE_SHEET_LAYOUTS.find((l) => l.moduleId === moduleId);
      const fileName = layout ? exportFileNameFor(layout) : `${moduleId}ValidationReport.xlsx`;
      const result = await this.safeExportForModuleIds(runtime, [moduleId], sharedCache);
      if (root && result.ok) {
        try {
          await writeBlobToPropertyFolder(root, folder, fileName, result.blob);
          return { moduleId, fileName, written: true as const, blob: null, error: null };
        } catch (e) {
          console.error('[Export] write failed', fileName, e);
          return {
            moduleId,
            fileName,
            written: false as const,
            blob: null,
            error: `${fileName}: ${e instanceof Error ? e.message : String(e)}`,
          };
        }
      }
      if (!result.ok) {
        return {
          moduleId,
          fileName,
          written: false as const,
          blob: null,
          error: `${moduleId}: ${result.message.replace(/\n/g, ' ')}`,
        };
      }
      return { moduleId, fileName, written: false as const, blob: result.blob, error: null };
    });

    const saved: { blob: Blob; fileName: string }[] = [];
    let fileCount = 0;
    const writeErrors: string[] = [];

    for (const item of exports) {
      if (item.error) {
        writeErrors.push(item.error);
        continue;
      }
      if (item.written) {
        fileCount += 1;
      } else if (item.blob) {
        saved.push({ blob: item.blob, fileName: `${folder}_${item.fileName}` });
        fileCount += 1;
      }
    }

    if (!root && saved.length > 0) {
      await downloadBlobsSequential(saved);
    }

    if (fileCount === 0) {
      const detail = writeErrors.length ? ` ${writeErrors.slice(0, 3).join('; ')}` : '';
      return { ok: false, message: `Export failed for all modules on this property.${detail}` };
    }
    if (writeErrors.length) {
      return { ok: true, fileCount, warnings: writeErrors };
    }
    return { ok: true, fileCount };
  }

  /**
   * Prompt for a folder, then write separate module reports per property under `{propertyCode}/`.
   */
  async exportPropertiesToFolder(propertyIds?: string[]): Promise<
    | {
        ok: true;
        count: number;
        fileCount: number;
        usedFolderPicker: boolean;
        exportFolderName?: string;
        warnings?: string[];
        /** Codes of selected properties that have no validated module (nothing to export). */
        skipped?: string[];
        /** Properties whose export failed (the others were still exported). */
        failed?: { code: string; message: string }[];
      }
    | { ok: false; message: string }
  > {
    const targets = this.properties().filter((p) => !propertyIds?.length || propertyIds.includes(p.id));
    const withData = targets.filter((p) => this.modulesToExportForProperty(p.id).length > 0);
    const skipped = targets.filter((p) => !withData.includes(p)).map((p) => propertyExportFolderName(p));
    if (skipped.length) {
      console.warn('[Export] properties skipped (no validated module):', skipped);
    }
    if (withData.length === 0) {
      return { ok: false, message: 'No validated properties to export. Run validation first.' };
    }

    this.exportBusy.set(true);
    this.exportStatus.set('Choose a folder for export…');
    try {
      const root = await pickExportDirectory();
      const usedFolderPicker = !!root;
      if (usedFolderPicker) {
        const allowed = await ensureDirectoryWriteAccess(root);
        if (!allowed) {
          return {
            ok: false,
            message:
              'Write access to the selected folder was denied. Choose a local folder (not read-only) and allow access when prompted.',
          };
        }
      } else if (typeof window !== 'undefined' && window.showDirectoryPicker) {
        return { ok: false, message: 'Export cancelled — no folder selected.' };
      }

      let count = 0;
      let fileCount = 0;
      const warnings: string[] = [];
      const failed: { code: string; message: string }[] = [];

      // One property failing (restore or export) is logged with its code and never stops the others.
      const batchExports = await mapWithConcurrency(withData, 1, async (property, index) => {
        const code = propertyExportFolderName(property);
        this.exportStatus.set(`Exporting ${code} (${index + 1} of ${withData.length})…`);
        try {
          await this.ensurePropertyRuntimeForView(property.id);
          const result = await this.exportPropertyModuleFiles(property.id, root);
          if (!result.ok) {
            console.error(`[Export] property ${code} failed: ${result.message}`);
          }
          return { code, result };
        } catch (e) {
          console.error(`[Export] property ${code} failed`, e);
          return {
            code,
            result: { ok: false as const, message: e instanceof Error ? e.message : String(e) },
          };
        }
      });

      for (const { code, result } of batchExports) {
        if (!result.ok) {
          failed.push({ code, message: result.message.replace(/\n/g, ' ') });
          continue;
        }
        count += 1;
        fileCount += result.fileCount;
        if (result.warnings?.length) {
          warnings.push(...result.warnings.map((w) => `${code}: ${w}`));
        }
      }
      console.info(
        `[Export] all properties: ${count} of ${withData.length} exported, ${failed.length} failed, ${skipped.length} skipped, ${fileCount} file(s).`,
      );

      if (count === 0) {
        const detail = failed[0] ? `${failed[0].code}: ${failed[0].message}` : '';
        return {
          ok: false,
          message: detail
            ? `Export failed for all selected properties. ${detail}`
            : 'Export failed for all selected properties.',
        };
      }
      return {
        ok: true,
        count,
        fileCount,
        usedFolderPicker,
        exportFolderName: root?.name,
        warnings: warnings.length ? warnings : undefined,
        skipped: skipped.length ? skipped : undefined,
        failed: failed.length ? failed : undefined,
      };
    } finally {
      this.exportBusy.set(false);
      this.exportStatus.set(null);
    }
  }

  private async ensureModuleReadyForExport(
    property: ValidationProperty,
    runtime: WorkbookRuntime,
    moduleId: string,
  ): Promise<void> {
    if (!this.computeModuleReadiness(property, moduleId).canRun) {
      return;
    }
    if (!this.moduleHasSheetData(runtime, moduleId)) {
      await this.engine.runSingleModule(runtime, property, moduleId);
    }
  }

  /**
   * Make sure every module being exported has its result sheet on the runtime.
   * Modules that were already validated are exported as-is (same data the grid shows, including
   * inline edits) — validation is only run for a module that has no result data yet.
   */
  private async revalidateModulesForExport(
    runtime: WorkbookRuntime,
    property: ValidationProperty,
    moduleIds: string[],
  ): Promise<ExportSelectedSheetsResult | { ok: true }> {
    for (const moduleId of moduleIds) {
      if (this.moduleHasSheetData(runtime, moduleId)) {
        continue;
      }
      const readiness = this.computeModuleReadiness(property, moduleId);
      if (!readiness.canRun) {
        const missing =
          readiness.missingSlots.length > 0
            ? readiness.missingSlots.join(', ')
            : 'required uploads';
        return {
          ok: false,
          message: `Cannot export ${moduleId}: missing ${missing}.`,
        };
      }
      await this.engine.runSingleModule(runtime, property, moduleId);
    }
    return { ok: true };
  }

  private async preparePropertyRuntimeForExport(
    propertyId: string,
    property: ValidationProperty,
    moduleIds: string[],
  ): Promise<WorkbookRuntime> {
    const runtime = await this.ensurePropertyRuntimeForView(propertyId);
    if (!runtime) {
      const fs = new BrowserFileSystemBridge();
      return this.ensurePropertyRuntime(property, fs, moduleIds);
    }
    return runtime;
  }

  private computeReadinessForModules(property: ValidationProperty, moduleIds: string[]): PropertyReadiness {
    const platformId = this.platformService.platformId();
    const slots = moduleIds.flatMap((id) => getBatchModuleReportSlots(id, platformId));
    const missingSlots: string[] = [];
    let readyFiles = 0;
    for (const slot of slots) {
      const upload = property.uploads[slot.slotKey];
      if (!upload) {
        if (slot.required) {
          missingSlots.push(slot.label);
        }
        continue;
      }
      if (slot.kind === 'folder') {
        const arr = upload as UploadedFileMeta[];
        if (arr.length === 0 && slot.required) {
          missingSlots.push(slot.label);
        } else if (arr.length > 0 && arr.every((f) => f.valid)) {
          readyFiles += 1;
        } else if (slot.required) {
          missingSlots.push(slot.label);
        }
      } else {
        const meta = upload as UploadedFileMeta;
        if (meta.valid) {
          readyFiles += 1;
        } else if (slot.required) {
          missingSlots.push(slot.label);
        }
      }
    }
    // The Property Matrix is optional in Data Setup, but the modules that compare against it cannot run without it.
    if (moduleIds.some((id) => moduleNeedsMatrix(id)) && !property.uploads[propertyMatrixSlotKey()]) {
      missingSlots.push('Property Matrix (upload it in Data Setup)');
    }
    const requiredFiles = slots.filter((s) => s.required).length;
    return {
      propertyId: property.id,
      requiredFiles,
      readyFiles,
      missingSlots,
      canRun: missingSlots.length === 0 && moduleIds.length > 0,
    };
  }

  private validateFile(file: File): UploadedFileMeta {
    const valid = ACCEPTED_EXT.test(file.name);
    return {
      file,
      virtualPath: '',
      parsed: false,
      valid,
      validationMessage: valid ? undefined : 'Unsupported file type. Use .xlsx, .xls, .xlsm, or .csv',
    };
  }
}
