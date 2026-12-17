import {
  ChangeDetectionStrategy,
  Component,
  DestroyRef,
  OnInit,
  computed,
  inject,
  input,
  output,
  signal,
} from '@angular/core';
import { CommonModule } from '@angular/common';
import { FormsModule } from '@angular/forms';
import { RouterLink } from '@angular/router';
import { AppIconComponent } from '../../shared/icon.component';
import { SelectMenuComponent, SelectOption } from '../../../shared/select-menu.component';
import { ModuleTabsComponent } from '../module-tabs/module-tabs.component';
import { DocumentUploadPanelComponent } from '../../shared/document-upload-panel.component';
import { PropertyBatchService } from '../../services/property-batch.service';
import { ValidationPlatformService } from '../../services/validation-platform.service';
import {
  buildingComplianceSlotKey,
  getBatchModuleReportSlots,
  getModuleDefinition,
  moduleNeedsMatrix,
  propertyMatrixSlotKey,
} from '../../services/module-slot.registry';
import type { ModuleValidationResult, PropertyFileSlot, UploadedFileMeta } from '../../models/property-batch.models';
import { jobKey } from '../../utils/validation-job.utils';
import { propertyDisplayLabel } from '../../utils/folder-export';
import {
  UPLOAD_FORMAT_HINT,
  droppedEntries,
  readEntryFiles,
  reportFilesFromFolder,
} from '../../shared/upload-file.utils';

function formatBytes(bytes: number): string {
  if (bytes < 1024) {
    return `${bytes} B`;
  }
  if (bytes < 1024 * 1024) {
    return `${Math.round(bytes / 1024)} KB`;
  }
  return `${(bytes / (1024 * 1024)).toFixed(1)} MB`;
}

function uploadLabel(meta: UploadedFileMeta | UploadedFileMeta[] | undefined): string | null {
  if (!meta) {
    return null;
  }
  if (Array.isArray(meta)) {
    if (meta.length === 0) {
      return null;
    }
    if (meta.length === 1) {
      return meta[0]!.file.name;
    }
    return `${meta.length} file(s)`;
  }
  return meta.file.name;
}

function uploadSize(meta: UploadedFileMeta | UploadedFileMeta[] | undefined): number | null {
  if (!meta) {
    return null;
  }
  if (Array.isArray(meta)) {
    return meta.length === 1 ? meta[0]!.file.size : null;
  }
  return meta.file.size;
}

function sizeLabelOf(meta: UploadedFileMeta | UploadedFileMeta[] | undefined): string | null {
  const size = uploadSize(meta);
  return size == null ? null : formatBytes(size);
}

function timeAgo(at: number, now: number): string {
  const secs = Math.max(0, Math.round((now - at) / 1000));
  if (secs < 45) {
    return 'just now';
  }
  const mins = Math.round(secs / 60);
  if (mins < 60) {
    return `${mins} min${mins === 1 ? '' : 's'} ago`;
  }
  const hours = Math.round(mins / 60);
  if (hours < 24) {
    return `${hours} hour${hours === 1 ? '' : 's'} ago`;
  }
  return new Date(at).toLocaleDateString('en-US');
}

export interface ReportRow {
  slot: PropertyFileSlot;
  loaded: boolean;
  fileName: string | null;
  sizeLabel: string | null;
  uploadedLabel: string;
  hint: string;
}

export interface SharedDocRow {
  id: 'matrix' | 'compliance';
  title: string;
  description: string;
  slotKey: string;
  fileName: string | null;
  sizeLabel: string | null;
  loaded: boolean;
  /** Not needed for this module (the Property Matrix is optional except for Property and Unit Type). */
  optional?: boolean;
}

@Component({
  selector: 'app-batch-module-workspace',
  standalone: true,
  imports: [
    CommonModule,
    FormsModule,
    RouterLink,
    AppIconComponent,
    ModuleTabsComponent,
    SelectMenuComponent,
    DocumentUploadPanelComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  templateUrl: './batch-module-workspace.component.html',
  styleUrl: './batch-module-workspace.component.scss',
})
export class BatchModuleWorkspaceComponent implements OnInit {
  readonly batch = inject(PropertyBatchService);
  readonly platform = inject(ValidationPlatformService);

  moduleId = input.required<string>();
  sectionLabel = input.required<string>();
  validateBusy = input(false);

  validateModule = output<void>();
  exportModule = output<void>();
  clearValidationData = output<void>();

  readonly propertyId = signal<string | null>(null);
  readonly uploadNotice = signal<string | null>(null);
  readonly dragOver = signal(false);
  /** Which report card is being dragged over (so only that card highlights). */
  readonly dragSlot = signal<string | null>(null);

  readonly moduleDef = computed(() => getModuleDefinition(this.moduleId(), this.platform.platformId()));

  readonly reportSlots = computed((): PropertyFileSlot[] =>
    getBatchModuleReportSlots(this.moduleId(), this.platform.platformId()),
  );

  readonly activeProperty = computed(() => {
    const id = this.propertyId();
    if (id) {
      return this.batch.properties().find((p) => p.id === id) ?? null;
    }
    const list = this.batch.properties();
    return list.length ? list[0] : null;
  });

  readonly sharedDocRows = computed((): SharedDocRow[] => {
    const prop = this.activeProperty();
    const matrixKey = propertyMatrixSlotKey();
    const complianceKey = buildingComplianceSlotKey();
    const matrixMeta = prop?.uploads[matrixKey];
    const complianceMeta = prop?.uploads[complianceKey];
    return [
      {
        id: 'matrix',
        title: 'Property Matrix',
        description: 'Excel file containing property definitions and mapping',
        slotKey: matrixKey,
        fileName: uploadLabel(matrixMeta),
        sizeLabel: sizeLabelOf(matrixMeta),
        loaded: !!matrixMeta,
        optional: !moduleNeedsMatrix(this.moduleId()),
      },
      {
        id: 'compliance',
        title: 'Compliance Workbook',
        description: 'Source compliance data used across property validation',
        slotKey: complianceKey,
        fileName: uploadLabel(complianceMeta),
        sizeLabel: sizeLabelOf(complianceMeta),
        loaded: !!complianceMeta,
      },
    ];
  });

  /** Shared files section is collapsed by default (compact status chips only). */
  readonly sharedExpanded = signal(false);

  toggleShared(): void {
    this.sharedExpanded.update((v) => !v);
  }

  readonly sharedReady = computed(() => this.sharedDocRows().every((r) => r.loaded || r.optional));

  readonly requiredProgress = computed(() => {
    const prop = this.activeProperty();
    const required = this.reportSlots().filter((s) => s.required);
    const loaded = prop ? required.filter((s) => !!prop.uploads[s.slotKey]).length : 0;
    return { loaded, total: required.length };
  });

  readonly canValidate = computed(() => {
    const prop = this.activeProperty();
    if (!prop) {
      return false;
    }
    const matrixKey = propertyMatrixSlotKey();
    const complianceKey = buildingComplianceSlotKey();
    if ((moduleNeedsMatrix(this.moduleId()) && !prop.uploads[matrixKey]) || !prop.uploads[complianceKey]) {
      return false;
    }
    return this.reportSlots().every((s) => !s.required || !!prop.uploads[s.slotKey]);
  });

  readonly moduleHint = computed(() => {
    const mod = this.moduleDef();
    if (!mod) {
      return '';
    }
    return `Upload the reports needed for ${mod.label.toLowerCase()} validation. The Compliance Workbook${moduleNeedsMatrix(mod.id) ? ' and Property Matrix' : ''} come${moduleNeedsMatrix(mod.id) ? '' : 's'} from Data Setup.`;
  });

  /** One row per report slot for the active property (drives the upload cards and the checklist). */
  readonly reportRows = computed((): ReportRow[] => {
    const prop = this.activeProperty();
    this.stampVersion();
    const now = this.now();
    return this.reportSlots().map((slot) => {
      const meta = prop?.uploads[slot.slotKey];
      const first = Array.isArray(meta) ? meta[0]?.file : meta?.file;
      const at = first ? this.batch.fileUploadedAt.get(first) : undefined;
      return {
        slot,
        loaded: !!uploadLabel(meta),
        fileName: uploadLabel(meta),
        sizeLabel: sizeLabelOf(meta),
        uploadedLabel: at ? `Uploaded ${timeAgo(at, now)}` : 'Uploaded',
        hint: this.reportSlotHint(slot),
      };
    });
  });

  readonly reportStats = computed(() => {
    const rows = this.reportRows();
    const required = rows.filter((r) => r.slot.required);
    const requiredLoaded = required.filter((r) => r.loaded).length;
    return {
      required: required.length,
      uploaded: rows.filter((r) => r.loaded).length,
      missing: required.length - requiredLoaded,
      percent: required.length ? Math.round((requiredLoaded / required.length) * 100) : 100,
    };
  });

  /** Latest validation result for the selected property and this module (read-only). */
  readonly moduleResult = computed((): ModuleValidationResult | null => {
    const prop = this.activeProperty();
    if (!prop) {
      return null;
    }
    const r = this.batch.jobResults()[jobKey(prop.id, this.moduleId())];
    return r && (r.status === 'pass' || r.status === 'warning' || r.status === 'error') ? r : null;
  });

  readonly resultLabel = computed(() => {
    switch (this.moduleResult()?.status) {
      case 'pass':
        return 'Passed';
      case 'warning':
        return 'Passed with warnings';
      case 'error':
        return 'Needs attention';
      default:
        return 'Not validated';
    }
  });

  private readonly destroyRef = inject(DestroyRef);
  private readonly now = signal(Date.now());
  private readonly stampVersion = signal(0);

  ngOnInit(): void {
    const timer = setInterval(() => this.now.set(Date.now()), 30_000);
    this.destroyRef.onDestroy(() => clearInterval(timer));
    const first = this.batch.properties()[0];
    if (first) {
      this.propertyId.set(first.id);
      this.batch.syncSharedUploadsForProperty(first.id);
    }
  }

  propertyLabel = propertyDisplayLabel;

  /** Options of the Property drop-down. */
  readonly propertyOptions = computed<SelectOption[]>(() => this.batch.properties().map((p) => ({ value: p.id, label: propertyDisplayLabel(p) })));

  onPropertyChange(id: string): void {
    this.propertyId.set(id);
    this.batch.syncSharedUploadsForProperty(id);
  }

  slotFileName(slotKey: string): string | null {
    const prop = this.activeProperty();
    if (!prop) {
      return null;
    }
    return uploadLabel(prop.uploads[slotKey]);
  }

  slotSizeLabel(slotKey: string): string | null {
    const prop = this.activeProperty();
    if (!prop) {
      return null;
    }
    const meta = prop.uploads[slotKey];
    const size = uploadSize(meta);
    return size != null ? formatBytes(size) : null;
  }

  reportLoaded(slotKey: string): boolean {
    return !!this.slotFileName(slotKey);
  }

  reportSlotHint(slot: PropertyFileSlot): string {
    if (slot.col === 'L') {
      return `Upload the Voyager report used for ${this.moduleDef()?.label.toLowerCase() ?? 'this module'} validation.`;
    }
    return `Upload the compliance source report used for ${this.moduleDef()?.label.toLowerCase() ?? 'this module'} validation.`;
  }

  reportSlotEmptyHint(slot: PropertyFileSlot): string {
    return slot.col === 'L'
      ? 'Upload the Voyager report to validate against source data.'
      : 'Upload the source report to validate against Voyager.';
  }

  onReportPick(event: Event, slotKey: string): void {
    const input = event.target as HTMLInputElement;
    const files = [...(input.files ?? [])];
    input.value = '';
    if (files.length) {
      void this.onFiles(slotKey, files);
    }
  }

  onReportFiles(slotKey: string, files: File[]): void {
    void this.onFiles(slotKey, files);
  }

  /** "Choose folder": every Excel/CSV file in the folder goes through the same path as picked files. */
  onFolderPick(event: Event, slotKey: string): void {
    const input = event.target as HTMLInputElement;
    const files = [...(input.files ?? [])];
    input.value = '';
    this.onFolderFiles(slotKey, files);
  }

  private onFolderFiles(slotKey: string, files: File[]): void {
    if (!files.length) {
      return;
    }
    const reports = reportFilesFromFolder(files);
    if (!reports.length) {
      this.uploadNotice.set(`No Excel or CSV files found in that folder. Use ${UPLOAD_FORMAT_HINT}.`);
      return;
    }
    void this.onFiles(slotKey, reports);
  }

  onFiles(slotKey: string, files: File[]): void {
    if (!files.length) {
      return;
    }
    const propCount = this.batch.properties().length;
    const before = this.slotFiles(slotKey);
    void this.batch
      .distributeModuleReportFiles(this.moduleId(), slotKey, files)
      .then(({ assigned, unmatched }) => {
        this.stampNewFiles(slotKey, before);
        if (propCount > 1) {
          if (assigned > 0) {
            this.uploadNotice.set(
              `Assigned ${assigned} file(s) to properties by code in the file name.`,
            );
          }
          if (unmatched.length) {
            this.uploadNotice.set(
              `Could not match: ${unmatched.join(', ')}. Include property code (e.g. b09) in each file name.`,
            );
          }
        } else {
          this.uploadNotice.set(null);
        }
      });
  }

  /** Display-only bookkeeping: remember when each newly attached file arrived. */
  private slotFiles(slotKey: string): Set<File> {
    const out = new Set<File>();
    for (const p of this.batch.properties()) {
      const meta = p.uploads[slotKey];
      for (const m of Array.isArray(meta) ? meta : meta ? [meta] : []) {
        out.add(m.file);
      }
    }
    return out;
  }

  private stampNewFiles(slotKey: string, before: Set<File>): void {
    const at = Date.now();
    for (const file of this.slotFiles(slotKey)) {
      if (!before.has(file)) {
        this.batch.fileUploadedAt.set(file, at);
      }
    }
    this.now.set(at);
    this.stampVersion.update((v) => v + 1);
  }

  onClear(slotKey: string): void {
    const prop = this.activeProperty();
    if (!prop) {
      return;
    }
    this.batch.clearSlot(prop.id, slotKey);
  }

  onDragOver(event: DragEvent, slotKey?: string): void {
    event.preventDefault();
    this.dragOver.set(true);
    this.dragSlot.set(slotKey ?? null);
  }

  onDragLeave(): void {
    this.dragOver.set(false);
    this.dragSlot.set(null);
  }

  onDrop(event: DragEvent, slotKey: string): void {
    event.preventDefault();
    this.dragOver.set(false);
    this.dragSlot.set(null);
    // a dropped folder: read its files now (the drag data is gone after this handler), then upload them like picked files
    const entries = droppedEntries(event.dataTransfer);
    if (entries.some((entry) => entry.isDirectory)) {
      void readEntryFiles(entries)
        .then((files) => this.onFolderFiles(slotKey, files))
        .catch(() => this.uploadNotice.set('The dropped folder could not be read. Try "Choose folder" instead.'));
      return;
    }
    const list = event.dataTransfer?.files;
    if (list?.length) {
      void this.onFiles(slotKey, [...list]);
    }
  }

  viewSharedFile(row: SharedDocRow): void {
    this.openSlotFile(row.slotKey);
  }

  viewReportFile(slotKey: string): void {
    this.openSlotFile(slotKey);
  }

  private openSlotFile(slotKey: string): void {
    const prop = this.activeProperty();
    if (!prop) {
      return;
    }
    const meta = prop.uploads[slotKey];
    const file = Array.isArray(meta) ? meta[0]?.file : meta?.file;
    if (!file) {
      return;
    }
    const url = URL.createObjectURL(file);
    window.open(url, '_blank');
    setTimeout(() => URL.revokeObjectURL(url), 60_000);
  }
}
