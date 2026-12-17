import { Component, OnInit, computed, inject, signal } from '@angular/core';
import { CommonModule } from '@angular/common';
import { FormsModule } from '@angular/forms';
import { ActivatedRoute, RouterLink } from '@angular/router';
import { validationModulesForPlatform } from '../../models/module-definitions';
import { ValidationPlatformService } from '../../services/validation-platform.service';
import { PropertyBatchService } from '../../services/property-batch.service';
import { WorkbookSessionService } from '../../services/workbook-session.service';
import { ClientValidationReportService } from '../../services/client-validation-report.service';
import {
  clientReportColumnsForModule,
  supportsClientValidationExport,
  type ClientReportColumnDef,
  type ClientValidationEditableField,
  type ClientValidationReportRow,
} from '../../models/client-validation-report.models';
import { downloadExcelBuffer, propertyDisplayLabel } from '../../utils/folder-export';
import { jobKey } from '../../utils/validation-job.utils';

type SortKey = ClientReportColumnDef['key'];

@Component({
  selector: 'app-client-validation-report-page',
  standalone: true,
  imports: [CommonModule, FormsModule, RouterLink],
  templateUrl: './client-validation-report-page.component.html',
  styleUrl: './client-validation-report-page.component.scss',
})
export class ClientValidationReportPageComponent implements OnInit {
  readonly batch = inject(PropertyBatchService);
  readonly session = inject(WorkbookSessionService);
  readonly platform = inject(ValidationPlatformService);
  readonly clientReport = inject(ClientValidationReportService);
  private readonly route = inject(ActivatedRoute);

  readonly modules = computed(() => validationModulesForPlatform(this.platform.platformId()));
  readonly multiProperty = computed(() => this.batch.properties().length > 0);
  readonly selectedPropertyId = signal<string | null>(null);
  readonly activeModuleId = signal('security-deposit');
  readonly statusFilter = signal<'all' | 'Pass' | 'Fail' | 'Partial'>('all');
  readonly searchText = signal('');
  readonly sortKey = signal<SortKey>('sourceUnit');
  readonly sortDir = signal<'asc' | 'desc'>('asc');
  readonly exportBusy = signal(false);
  readonly message = signal<string | null>(null);
  readonly runtimeRevision = signal(0);

  readonly clientReportColumns = computed(() => clientReportColumnsForModule(this.activeModuleId()));

  readonly activeLabel = computed(
    () => this.modules().find((m) => m.id === this.activeModuleId())?.label ?? '',
  );

  readonly activeRuntime = computed(() => {
    this.runtimeRevision();
    if (this.multiProperty()) {
      const pid = this.selectedPropertyId();
      return pid ? this.batch.getPropertyRuntime(pid) : null;
    }
    return this.session.runtime();
  });

  readonly rawRows = computed(() => {
    const rev = this.runtimeRevision();
    return this.clientReport.rowsForModule(this.activeRuntime(), this.activeModuleId(), rev);
  });

  readonly filteredRows = computed(() => {
    const q = this.searchText().trim().toLowerCase();
    const st = this.statusFilter();
    let rows = this.rawRows();
    if (st !== 'all') {
      rows = rows.filter((r) => r.validationStatus === st);
    }
    if (q) {
      rows = rows.filter((r) => this.rowSearchText(r).includes(q));
    }
    const key = this.sortKey();
    const dir = this.sortDir();
    return [...rows].sort((a, b) => {
      const cmp = this.cellText(a, key).localeCompare(this.cellText(b, key), undefined, {
        numeric: true,
        sensitivity: 'base',
      });
      return dir === 'asc' ? cmp : -cmp;
    });
  });

  readonly hasData = computed(() => this.rawRows().length > 0);
  readonly exportSupported = computed(() => supportsClientValidationExport(this.activeModuleId()));

  private editDebounce: ReturnType<typeof setTimeout> | null = null;
  private pendingEdit: {
    row: ClientValidationReportRow;
    field: ClientValidationEditableField;
    value: string;
  } | null = null;

  ngOnInit(): void {
    this.route.queryParamMap.subscribe((params) => {
      const mod = params.get('module');
      if (mod && this.modules().some((m) => m.id === mod)) {
        this.activeModuleId.set(mod);
      }
    });

    if (this.multiProperty()) {
      const props = this.batch.properties();
      const last = this.batch.lastValidatedModuleId();
      if (last) {
        this.activeModuleId.set(last);
      }
      this.selectedPropertyId.set(props[0]?.id ?? null);
      void this.ensureRuntime();
    } else {
      void this.ensureRuntime();
    }
  }

  onCellEdit(row: ClientValidationReportRow, field: ClientValidationEditableField, value: string): void {
    this.pendingEdit = { row, field, value };
    if (this.editDebounce !== null) {
      clearTimeout(this.editDebounce);
    }
    this.editDebounce = setTimeout(() => this.flushCellEdit(), 280);
  }

  private flushCellEdit(): void {
    const pending = this.pendingEdit;
    this.pendingEdit = null;
    this.editDebounce = null;
    if (!pending) {
      return;
    }
    const rt = this.activeRuntime();
    if (!rt) {
      return;
    }
    this.clientReport.applyCellEdit(rt, this.activeModuleId(), pending.row, pending.field, pending.value);
    this.runtimeRevision.update((n) => n + 1);
  }

  async ensureRuntime(): Promise<void> {
    if (this.multiProperty()) {
      const pid = this.selectedPropertyId();
      if (!pid) {
        return;
      }
      await this.batch.ensurePropertyRuntimeForView(pid);
    }
    this.clientReport.clearRowCache();
    this.runtimeRevision.update((n) => n + 1);
  }

  async onPropertyChange(id: string): Promise<void> {
    this.selectedPropertyId.set(id || null);
    await this.ensureRuntime();
  }

  async onModuleChange(moduleId: string): Promise<void> {
    this.activeModuleId.set(moduleId);
    this.sortKey.set('sourceUnit');
    await this.ensureRuntime();
  }

  toggleSort(key: SortKey): void {
    if (this.sortKey() === key) {
      this.sortDir.update((d) => (d === 'asc' ? 'desc' : 'asc'));
    } else {
      this.sortKey.set(key);
      this.sortDir.set('asc');
    }
  }

  sortIcon(key: SortKey): string {
    if (this.sortKey() !== key) {
      return '↕';
    }
    return this.sortDir() === 'asc' ? '↑' : '↓';
  }

  cellText(row: ClientValidationReportRow, key: SortKey): string {
    const v = row[key as keyof ClientValidationReportRow];
    return v === undefined || v === null ? '' : String(v);
  }

  private rowSearchText(row: ClientValidationReportRow): string {
    return [
      row.sourceUnit,
      row.personName,
      row.voyagerPersonName,
      row.voyagerTenantCode,
      row.rent,
      row.subsidy,
      row.chargeLabel,
      row.voyagerChargeLabel,
    ]
      .filter(Boolean)
      .join(' ')
      .toLowerCase();
  }

  /** Read-only pill cells: overall status, or the TRUE / FALSE result of one validation check. */
  pillText(row: ClientValidationReportRow, key: SortKey): string {
    if (key === 'tenantValidation' || key === 'chargeValidation' || key === 'amountValidation') {
      return this.cellText(row, key);
    }
    return row.validationStatus;
  }

  pillTone(row: ClientValidationReportRow, key: SortKey): 'pass' | 'fail' | 'partial' {
    if (key === 'tenantValidation' || key === 'chargeValidation' || key === 'amountValidation') {
      return this.cellText(row, key) === 'TRUE' ? 'pass' : 'fail';
    }
    return this.statusTone(row.validationStatus);
  }

  statusTone(status: ClientValidationReportRow['validationStatus']): 'pass' | 'fail' | 'partial' {
    if (status === 'Pass') {
      return 'pass';
    }
    if (status === 'Partial') {
      return 'partial';
    }
    return 'fail';
  }

  /** Download every property of the batch into one workbook (summary sheet + one sheet per property). */
  async downloadAllProperties(): Promise<void> {
    this.message.set(null);
    const properties = this.batch.properties();
    const moduleId = this.activeModuleId();
    if (properties.length === 0 || this.exportBusy()) {
      return;
    }
    this.exportBusy.set(true);
    try {
      if (this.pendingEdit) {
        if (this.editDebounce !== null) {
          clearTimeout(this.editDebounce);
        }
        this.flushCellEdit();
      }
      const { buffer, fileName, summary } = await this.clientReport.exportAllPropertiesClientReport(
        properties,
        moduleId,
        (p) => this.batch.ensurePropertyRuntimeForView(p.id),
        (done, total, label) =>
          this.message.set(label ? `Exporting ${label} (${done + 1} of ${total})…` : 'Building workbook…'),
      );
      const started = downloadExcelBuffer(buffer, fileName);
      const exported = summary.filter((s) => s.sheetName !== '').length;
      const failed = summary.filter((s) => s.status === 'Failed');
      const skipped = summary.filter((s) => s.status === 'Skipped');
      const uiRows = summary.reduce((t, s) => t + s.uiRows, 0);
      const fileRows = summary.reduce((t, s) => t + s.exportedRows, 0);
      let msg = started
        ? `Downloaded ${fileName}: ${exported} of ${properties.length} propert${properties.length === 1 ? 'y' : 'ies'}, ${fileRows} of ${uiRows} row(s).`
        : `The browser did not start the download of ${fileName}.`;
      if (failed.length) {
        msg += ` Failed: ${failed.map((f) => `${f.code} (${f.message})`).join('; ')}.`;
      }
      if (skipped.length) {
        msg += ` Skipped (no data): ${skipped.map((s) => s.code).join(', ')}.`;
      }
      this.message.set(msg);
    } catch (e) {
      console.error(`[ClientValidationReport] ${moduleId}: all-properties download failed`, e);
      this.message.set(`Download failed: ${e instanceof Error ? e.message : String(e)}`);
    } finally {
      this.exportBusy.set(false);
    }
  }

  async downloadClientReport(): Promise<void> {
    this.message.set(null);
    if (this.exportBusy()) {
      return;
    }
    // A property opened from the list may not have its workbook restored yet.
    const selected = this.selectedPropertyId();
    if (this.multiProperty() && selected) {
      try {
        await this.batch.ensurePropertyRuntimeForView(selected);
        this.runtimeRevision.update((n) => n + 1);
      } catch (e) {
        console.error('[ClientValidationReport] could not restore the property workbook', selected, e);
      }
    }
    const rt = this.activeRuntime();
    if (!rt) {
      console.error('[ClientValidationReport] download blocked: no runtime for', selected ?? 'session');
      this.message.set('No validation workbook in memory. Run validation on Setup first.');
      return;
    }
    // Commit a still-debounced grid edit first so the file contains exactly what the grid shows.
    if (this.pendingEdit) {
      if (this.editDebounce !== null) {
        clearTimeout(this.editDebounce);
      }
      this.flushCellEdit();
    }
    const pid = this.selectedPropertyId();
    const property = pid ? this.batch.properties().find((p) => p.id === pid) ?? null : null;
    const moduleId = this.activeModuleId();
    this.exportBusy.set(true);
    try {
      // Reuse the validated dataset already computed for the grid (no recalculation during export).
      const { buffer, fileName, stats } = await this.clientReport.exportClientReport(
        rt,
        property,
        moduleId,
        this.rawRows(),
      );
      if (!buffer || buffer.byteLength === 0) {
        throw new Error('Export produced an empty file.');
      }
      const started = downloadExcelBuffer(buffer, fileName);
      console.info(`[ClientValidationReport] ${moduleId}: download ${started ? 'started' : 'FAILED'}`, {
        fileName,
        bytes: buffer.byteLength,
      });
      const counts = `${stats.exportedRows} of ${stats.uiRows} row(s) in the file`;
      const missing =
        stats.missingRows.length > 0
          ? ` ${stats.missingRows.length} row(s) shown here were not found in the client file (it may have been replaced after validation).`
          : '';
      this.message.set(
        started
          ? `Downloaded ${fileName} — ${counts}.${missing}`
          : `The browser did not start the download of ${fileName}.`,
      );
    } catch (e) {
      const msg = e instanceof Error ? e.message : String(e);
      console.error(`[ClientValidationReport] ${moduleId}: download failed`, e);
      this.message.set(`Download failed: ${msg}`);
    } finally {
      this.exportBusy.set(false);
    }
  }

  propertyLabel(): string {
    const pid = this.selectedPropertyId();
    if (!pid) {
      return '';
    }
    const p = this.batch.properties().find((x) => x.id === pid);
    return p ? propertyDisplayLabel(p) : pid;
  }

  moduleValidated(): boolean {
    const pid = this.selectedPropertyId();
    const mid = this.activeModuleId();
    if (!pid) {
      return this.hasData();
    }
    return (
      this.batch.validatedModuleIdsForProperty(pid).includes(mid) ||
      !!this.batch.jobResults()[jobKey(pid, mid)]
    );
  }
}
