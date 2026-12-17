import { Injectable, inject, signal } from '@angular/core';
import { ToastrService } from './toastr.adapter';
import type { ValidationMessage } from '../models/validation.models';
import { ValidationModuleDefinition, validationModulesForPlatform } from '../models/module-definitions';
import { WorkbookRuntime } from './workbook-runtime';
import { WorkbookTemplateService } from './workbook-template.service';
import { ValidationOrchestratorService } from './validation-orchestrator.service';
import { ValidationPlatformService } from './validation-platform.service';
import { BrowserFileSystemBridge } from './browser-file-system-bridge';
import { getFileSlotsForModule } from './module-slot.registry';
import { cleanTrim } from '../utils/excel-common';
import { REALPAGE_MODULE_SHEET_LAYOUTS } from '../utils/module-sheet-layouts';

type FilterSheet = 'Main_Filter' | 'Filter';
type ModuleGroup = 'main' | 'tenant';

@Injectable({ providedIn: 'root' })
export class WorkbookSessionService {
  private readonly templateService = inject(WorkbookTemplateService);
  private readonly orchestrator = inject(ValidationOrchestratorService);
  private readonly platformService = inject(ValidationPlatformService);
  private readonly toastr = inject(ToastrService);

  readonly runtime = signal<WorkbookRuntime | null>(null);
  readonly messages = signal<ValidationMessage[]>([]);
  readonly busy = signal(false);
  /** Module ids of the last validation run (used to open the right result tab). */
  readonly lastRunModules = signal<string[]>([]);

  /** Virtual paths â†’ uploaded files (same model as batch validation). */
  private readonly fsBridge = new BrowserFileSystemBridge();
  private readonly uploadRegistry = new Map<string, File>();
  /** slot key sheet-row-col â†’ display label for UI */
  readonly boundPaths = signal<Record<string, string>>({});
  readonly boundFileSizes = signal<Record<string, number>>({});
  /** Bumped whenever AA flags change so checkboxes re-render. */
  private readonly flagsVersion = signal(0);
  private initPromise: Promise<void> | null = null;

  async reinitializeForPlatform(): Promise<void> {
    this.runtime.set(null);
    this.initPromise = null;
    this.messages.set([]);
    this.lastRunModules.set([]);
    this.uploadRegistry.clear();
    this.fsBridge.clear();
    this.boundPaths.set({});
    this.boundFileSizes.set({});
    await this.initialize();
  }

  /** Idempotent: the runtime (flags, paths, results) survives navigation between pages. */
  async initialize(): Promise<void> {
    const def = this.platformService.platform();
    if (!def.templateReady) {
      this.runtime.set(null);
      return;
    }
    if (this.runtime()) {
      return;
    }
    if (!this.initPromise) {
      this.initPromise = this.createRuntime().finally(() => {
        this.initPromise = null;
      });
    }
    await this.initPromise;
  }

  private async createRuntime(): Promise<void> {
    this.fsBridge.clear();
    this.uploadRegistry.clear();
    this.boundPaths.set({});
    this.boundFileSizes.set({});
    const platformId = this.platformService.platformId();
    const sheets = await this.templateService.loadTemplateSheets(platformId);
    const runtime = WorkbookRuntime.fromSheetMap(Object.fromEntries(sheets), {
      platformId,
      notify: (message, severity) => this.pushMessage(severity, message),
      userMessage: (message, kind) => {
        const map = { info: 'info', exclamation: 'warning', critical: 'error' } as const;
        this.toastr.show(message, 'Validation Tool', undefined, map[kind]);
      },
      fs: this.fsBridge,
      resolveUpload: (key) => this.uploadRegistry.get(cleanTrim(key)),
    });
    this.runtime.set(runtime);
  }

  setModuleEnabled(sheet: FilterSheet, row: number, enabled: boolean): void {
    const rt = this.runtime();
    if (!rt) {
      return;
    }
    rt.getSheet(sheet).setCol(row, 'AA', enabled);
    this.flagsVersion.update((v) => v + 1);
  }

  isModuleEnabled(sheet: FilterSheet, row: number): boolean {
    this.flagsVersion();
    const rt = this.runtime();
    if (!rt) {
      return false;
    }
    const v = rt.getSheet(sheet).getCol(row, 'AA');
    return v === true || v === 'TRUE' || v === 'True' || v === 1;
  }

  selectedModules(group?: ModuleGroup): ValidationModuleDefinition[] {
    return validationModulesForPlatform(this.platformService.platformId()).filter(
      (m) => (!group || m.group === group) && this.isModuleEnabled(m.sheet, m.enableRow),
    );
  }

  /** Bind uploaded file(s) to Main_Filter / Filter path cells (VBA D/L columns). */
  async bindSlotUpload(
    sheet: FilterSheet,
    row: number,
    column: 'D' | 'L',
    kind: 'file' | 'folder',
    files: File[],
  ): Promise<void> {
    const rt = this.runtime();
    if (!rt || files.length === 0) {
      return;
    }
    const slotKey = `${sheet}-${row}-${column}`;
    const virtualBase = this.virtualBase(sheet, row, column);
    this.removeSlotFiles(sheet, row, column);

    const writePathToFilterSheet = (path: string): void => {
      const ws = rt.getSheet(sheet);
      if (column === 'D') {
        ws.setMergedRowValues(row, 'D', 'J', path);
      } else {
        ws.setMergedRowValues(row, 'L', 'R', path);
      }
    };

    if (kind === 'folder') {
      const excel = files.filter((f) => /\.(xlsx|xls|xlsm)$/i.test(f.name));
      await this.fsBridge.registerFilesInFolder(virtualBase, excel);
      writePathToFilterSheet(virtualBase);
      this.boundPaths.update((m) => ({
        ...m,
        [slotKey]: excel.length === 1 ? excel[0].name : `${excel.length} Excel file(s) in folder`,
      }));
      this.boundFileSizes.update((m) => {
        if (excel.length === 1) {
          return { ...m, [slotKey]: excel[0].size };
        }
        const next = { ...m };
        delete next[slotKey];
        return next;
      });
      return;
    }

    const file = files[0];
    const virtualPath = `${virtualBase}${file.name}`;
    await this.fsBridge.registerFile(virtualPath, file);
    this.uploadRegistry.set(virtualPath, file);
    writePathToFilterSheet(virtualPath);
    this.boundPaths.update((m) => ({ ...m, [slotKey]: file.name }));
    this.boundFileSizes.update((m) => ({ ...m, [slotKey]: file.size }));
  }

  clearSlot(sheet: FilterSheet, row: number, column: 'D' | 'L'): void {
    const rt = this.runtime();
    if (rt) {
      const ws = rt.getSheet(sheet);
      if (column === 'D') {
        ws.setMergedRowValues(row, 'D', 'J', '');
      } else {
        ws.setMergedRowValues(row, 'L', 'R', '');
      }
    }
    this.removeSlotFiles(sheet, row, column);
    const slotKey = `${sheet}-${row}-${column}`;
    this.boundPaths.update((m) => {
      const next = { ...m };
      delete next[slotKey];
      return next;
    });
    this.boundFileSizes.update((m) => {
      const next = { ...m };
      delete next[slotKey];
      return next;
    });
  }

  slotLabel(sheet: FilterSheet, row: number, column: 'D' | 'L'): string | null {
    return this.boundPaths()[`${sheet}-${row}-${column}`] ?? null;
  }

  slotFileSize(sheet: FilterSheet, row: number, column: 'D' | 'L'): number | null {
    const bytes = this.boundFileSizes()[`${sheet}-${row}-${column}`];
    return bytes == null ? null : bytes;
  }

  moduleDefinition(moduleId: string): ValidationModuleDefinition | undefined {
    return validationModulesForPlatform(this.platformService.platformId()).find((m) => m.id === moduleId);
  }

  async runModuleValidation(moduleId: string): Promise<boolean> {
    if (!this.ensurePlatformReady()) {
      return false;
    }
    const mod = this.moduleDefinition(moduleId);
    if (!mod) {
      return false;
    }
    this.setModuleEnabled(mod.sheet, mod.enableRow, true);
    const missing = this.missingFiles([mod]);
    if (missing.length > 0) {
      for (const m of missing) {
        this.pushMessage('warning', `${m} — file not loaded.`);
      }
      this.toastr.warning(`Load the required files first:\n${missing.join('\n')}`, 'Validation Tool');
      return false;
    }
    const ok = await this.run(async (rt) => {
      await this.orchestrator.validateSingleModule(rt, moduleId);
    });
    if (ok) {
      this.lastRunModules.update((prev) => [...new Set([...prev, moduleId])]);
      this.pushMessage('info', `${mod.label} validation completed.`);
    }
    return ok;
  }

  async clearModuleFilter(moduleId: string): Promise<void> {
    const mod = this.moduleDefinition(moduleId);
    const rt = this.runtime();
    if (!mod || !rt) {
      return;
    }
    this.messages.set([]);
    try {
      this.orchestrator.clearFilterForModule(rt, moduleId);
    } catch (e) {
      this.pushMessage('error', e instanceof Error ? e.message : String(e));
    }
    for (const slot of getFileSlotsForModule(mod.id, this.platformService.platformId())) {
      this.clearSlot(slot.sheet, slot.row, slot.col);
    }
    this.pushMessage('info', `Filter and files cleared for ${mod.label}.`);
  }

  async clearModuleData(moduleId: string): Promise<void> {
    const mod = this.moduleDefinition(moduleId);
    if (!mod) {
      return;
    }
    this.setModuleEnabled(mod.sheet, mod.enableRow, true);
    await this.run(async (rt) => this.orchestrator.clearDataForModule(rt, moduleId));
  }

  async exportModuleValidation(moduleId: string): Promise<Blob | null> {
    const mod = this.moduleDefinition(moduleId);
    if (!mod) {
      return null;
    }
    this.setModuleEnabled(mod.sheet, mod.enableRow, true);
    return this.exportModules([moduleId]);
  }

  async runMainValidations(): Promise<boolean> {
    return this.runGroup('main');
  }

  async runTenantValidations(): Promise<boolean> {
    return this.runGroup('tenant');
  }

  async runAllValidations(): Promise<boolean> {
    return this.runGroup(undefined);
  }

  private async runGroup(group: ModuleGroup | undefined): Promise<boolean> {
    if (!this.ensurePlatformReady()) {
      return false;
    }
    const selected = this.selectedModules(group);
    this.messages.set([]);
    if (selected.length === 0) {
      this.warn('Select at least one validation (tick its checkbox) before pressing Validate.');
      return false;
    }
    const missing = this.missingFiles(selected);
    if (missing.length > 0) {
      for (const m of missing) {
        this.pushMessage('warning', `${m} â€” file not loaded.`);
      }
      this.toastr.warning(
        `Load the required files first:\n${missing.join('\n')}`,
        'Validation Tool',
      );
      return false;
    }
    const ok = await this.run(async (rt) => {
      if (group === 'main' || group === undefined) {
        this.orchestrator.validateTemplatesMain(rt);
      }
      if (group === 'tenant' || group === undefined) {
        await this.orchestrator.validateTemplates(rt);
      }
    });
    if (ok) {
      this.lastRunModules.update((prev) => [...new Set([...prev, ...selected.map((m) => m.id)])]);
      this.pushMessage(
        'info',
        `Validation completed for: ${selected.map((m) => m.label).join(', ')}.`,
      );
    }
    return ok;
  }

  private missingFiles(modules: ValidationModuleDefinition[]): string[] {
    const bound = this.boundPaths();
    const out: string[] = [];
    for (const mod of modules) {
      for (const slot of getFileSlotsForModule(mod.id, this.platformService.platformId())) {
        if (slot.required && !bound[`${slot.sheet}-${slot.row}-${slot.col}`]) {
          out.push(`${mod.label}: ${slot.label}`);
        }
      }
    }
    return out;
  }

  private ensurePlatformReady(): boolean {
    const def = this.platformService.platform();
    if (def.templateReady) {
      return true;
    }
    this.toastr.warning('Workbook template is not ready for this platform.', 'Validation Tool');
    return false;
  }

  /**
   * Clear filter: runs the macro's Clear_*_Filter for the ticked validations and removes the
   * loaded files. If nothing is ticked, every file of that panel is cleared.
   */
  async clearMainFilters(): Promise<void> {
    await this.clearFilters('main');
  }

  async clearTenantFilters(): Promise<void> {
    await this.clearFilters('tenant');
  }

  private async clearFilters(group: ModuleGroup): Promise<void> {
    const rt = this.runtime();
    if (!rt) {
      return;
    }
    const ticked = this.selectedModules(group);
    const targets =
      ticked.length > 0
        ? ticked
        : validationModulesForPlatform(this.platformService.platformId()).filter((m) => m.group === group);
    this.messages.set([]);
    try {
      if (group === 'main') {
        this.orchestrator.clearFiltersMain(rt);
      } else {
        this.orchestrator.clearFilters(rt);
      }
    } catch (e) {
      this.pushMessage('error', e instanceof Error ? e.message : String(e));
    }
    for (const mod of targets) {
      for (const slot of getFileSlotsForModule(mod.id, this.platformService.platformId())) {
        this.clearSlot(slot.sheet, slot.row, slot.col);
      }
    }
    this.flagsVersion.update((v) => v + 1);
    this.pushMessage('info', `Files cleared for: ${targets.map((m) => m.label).join(', ')}.`);
  }

  async clearMainData(): Promise<void> {
    if (this.selectedModules('main').length === 0) {
      this.warn('Select the validation(s) whose result sheets you want to clear.');
      return;
    }
    await this.run(async (rt) => this.orchestrator.clearDataMain(rt));
  }

  async clearTenantData(): Promise<void> {
    if (this.selectedModules('tenant').length === 0) {
      this.warn('Select the validation(s) whose result sheets you want to clear.');
      return;
    }
    await this.run(async (rt) => this.orchestrator.clearData(rt));
  }

  async exportTenantSheets(): Promise<Blob | null> {
    return this.exportBlob(async () => {
      const rt = this.runtime();
      if (!rt) {
        return null;
      }
      return this.orchestrator.exportSelectedSheets(rt);
    });
  }

  async exportMainSheets(): Promise<Blob | null> {
    return this.exportBlob(async () => {
      const rt = this.runtime();
      if (!rt) {
        return null;
      }
      return this.orchestrator.exportSelectedSheetsMain(rt);
    });
  }

  /** One .xlsx: validation result sheets + Compliance + Voyager sources (macro-equivalent). */
  async exportAllSelectedSheets(): Promise<Blob | null> {
    if (this.selectedModules().length === 0) {
      this.warn('Select at least one validation to export.');
      return null;
    }
    return this.exportBlob(async () => {
      const rt = this.runtime();
      if (!rt) {
        return null;
      }
      return this.orchestrator.exportAllSelectedSheets(rt);
    });
  }

  /** Module ids with result data on the workbook and/or validated since last clear. */
  modulesWithData(): string[] {
    const rt = this.runtime();
    const fromSheets =
      rt == null
        ? []
        : REALPAGE_MODULE_SHEET_LAYOUTS.filter((l) => {
            const ws = rt.tryGetSheet(l.sheetName);
            return !!ws && ws.countAFromRow(7) > 0;
          }).map((l) => l.moduleId);
    return [...new Set([...fromSheets, ...this.lastRunModules()])];
  }

  /**
   * Export chosen modules (validation sheet + source + Voyager sheets) â€” used by the Results tab,
   * independent of the Setup checkboxes.
   */
  async exportModules(moduleIds: string[]): Promise<Blob | null> {
    const rt = this.runtime();
    if (!rt || moduleIds.length === 0) {
      return null;
    }
    return this.exportBlob(() => this.orchestrator.exportForModuleIds(rt, moduleIds));
  }

  private async exportBlob(
    fn: () => Promise<{ ok: true; blob: Blob } | { ok: false; message: string } | null>,
  ): Promise<Blob | null> {
    let result: { ok: true; blob: Blob } | { ok: false; message: string } | null;
    try {
      result = await fn();
    } catch (e) {
      const msg = e instanceof Error ? e.message : String(e);
      this.pushMessage('error', `Export failed: ${msg}`);
      this.toastr.error(msg, 'Export');
      return null;
    }
    if (!result) {
      return null;
    }
    if (!result.ok) {
      this.pushMessage('warning', result.message.replace(/\n/g, ' '));
      this.toastr.warning(result.message, 'Export');
      return null;
    }
    this.pushMessage('info', 'Export completed successfully.');
    return result.blob;
  }

  /** @returns true when the macros finished without warnings or errors. */
  private async run(fn: (rt: WorkbookRuntime) => void | Promise<void>): Promise<boolean> {
    const rt = this.runtime();
    if (!rt) {
      return false;
    }
    this.busy.set(true);
    this.messages.set([]);
    try {
      await fn(rt);
      return !this.messages().some((m) => m.severity === 'warning' || m.severity === 'error');
    } catch (e) {
      const msg = e instanceof Error ? e.message : String(e);
      this.pushMessage('error', msg);
      this.toastr.error(msg, 'Validation');
      return false;
    } finally {
      this.busy.set(false);
    }
  }

  private virtualBase(sheet: FilterSheet, row: number, column: 'D' | 'L'): string {
    return `virtual/${sheet}/${row}${column}/`;
  }

  private removeSlotFiles(sheet: FilterSheet, row: number, column: 'D' | 'L'): void {
    const prefix = this.virtualBase(sheet, row, column);
    this.fsBridge.removeByPrefix(prefix);
    for (const key of [...this.uploadRegistry.keys()]) {
      if (key.startsWith(prefix)) {
        this.uploadRegistry.delete(key);
      }
    }
  }

  private warn(message: string): void {
    this.pushMessage('warning', message);
    this.toastr.warning(message, 'Validation Tool');
  }

  private pushMessage(severity: ValidationMessage['severity'], message: string): void {
    this.messages.update((list) => [...list, { severity, message }]);
  }
}
