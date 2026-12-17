import { Component, OnInit, computed, inject, signal } from '@angular/core';
import { CommonModule } from '@angular/common';
import { ActivatedRoute, RouterLink } from '@angular/router';
import { validationModulesForPlatform } from '../../models/module-definitions';
import { WorkbookSessionService } from '../../services/workbook-session.service';
import { PropertyBatchService } from '../../services/property-batch.service';
import { ValidationPlatformService } from '../../services/validation-platform.service';
import { jobKey } from '../../utils/validation-job.utils';
import {
  downloadBlob,
  pickExportDirectory,
  propertyDisplayLabel,
  propertyExportFolderName,
} from '../../utils/folder-export';
import { SelectMenuComponent, SelectOption } from '../../../shared/select-menu.component';
import { ModuleResultViewerComponent } from '../module-result-viewer/module-result-viewer.component';
import { ModuleTabsComponent } from '../module-tabs/module-tabs.component';
import { REALPAGE_MODULE_SHEET_LAYOUTS, exportFileNameFor } from '../../utils/module-sheet-layouts';

@Component({
  selector: 'app-validation-results-page',
  standalone: true,
  imports: [CommonModule, RouterLink, ModuleResultViewerComponent, ModuleTabsComponent, SelectMenuComponent],
  templateUrl: './validation-results-page.component.html',
  styleUrl: './validation-results-page.component.scss',
})
export class ValidationResultsPageComponent implements OnInit {
  readonly session = inject(WorkbookSessionService);
  readonly batch = inject(PropertyBatchService);
  readonly platform = inject(ValidationPlatformService);
  private readonly route = inject(ActivatedRoute);

  readonly multiProperty = computed(() => this.batch.properties().length > 0);
  readonly selectedPropertyId = signal<string | null>(null);
  readonly statusFilter = signal<'all' | 'success' | 'error' | 'warning'>('all');
  readonly exportMessage = signal<string | null>(null);
  readonly runtimeRevision = signal(0);
  readonly gridRestoring = signal(false);

  readonly modules = computed(() => validationModulesForPlatform(this.platform.platformId()));
  readonly withData = signal<string[]>(this.session.modulesWithData());

  readonly activeModuleId = signal<string>(this.resolveInitialModuleId());

  readonly activeLabel = computed(
    () => this.modules().find((m) => m.id === this.activeModuleId())?.label ?? '',
  );

  readonly activeHasData = computed(() => {
    if (this.multiProperty()) {
      const pid = this.selectedPropertyId();
      const mid = this.activeModuleId();
      if (!pid) {
        return false;
      }
      if (this.batch.validatedModuleIdsForProperty(pid).includes(mid)) {
        return true;
      }
      const stored = this.batch.jobResults()[jobKey(pid, mid)];
      return !!stored && stored.status !== 'not_run' && stored.status !== 'blocked';
    }
    return this.withData().includes(this.activeModuleId());
  });

  readonly activeRuntime = computed(() => {
    this.runtimeRevision();
    if (this.multiProperty()) {
      const pid = this.selectedPropertyId();
      return pid ? this.batch.getPropertyRuntime(pid) : null;
    }
    return this.session.runtime();
  });

  /** Every property that has a result for the open module (before the status filter). */
  private readonly allJobRows = computed(() => {
    if (!this.multiProperty()) {
      return [];
    }
    const moduleFilter = this.activeModuleId();
    const props = this.batch.properties();
    const rows: {
      propertyId: string;
      propertyLabel: string;
      moduleId: string;
      moduleLabel: string;
      status: string;
      message: string;
    }[] = [];
    for (const prop of props) {
      const result = this.batch.jobResults()[jobKey(prop.id, moduleFilter)];
      if (!result || result.status === 'not_run') {
        continue;
      }
      const mod = this.modules().find((m) => m.id === moduleFilter);
      rows.push({
        propertyId: prop.id,
        propertyLabel: propertyDisplayLabel(prop),
        moduleId: moduleFilter,
        moduleLabel: mod?.label ?? moduleFilter,
        status: result.status,
        message:
          result.errorChecks > 0
            ? `${result.errorChecks} error(s)`
            : result.warningChecks > 0
              ? `${result.warningChecks} warning(s)`
              : 'OK',
      });
    }
    return rows;
  });

  /** The rows that pass the status filter. */
  readonly jobRows = computed(() => {
    const filter = this.statusFilter();
    return this.allJobRows().filter((r) =>
      filter === 'all'
        ? true
        : filter === 'success'
          ? r.status === 'pass'
          : filter === 'warning'
            ? r.status === 'warning'
            : r.status === 'error' || r.status === 'blocked',
    );
  });

  /** Property drop-down: the rows that pass the status filter (plus the open property, so it never disappears). */
  readonly propertyOptions = computed<SelectOption[]>(() => {
    const rows = this.jobRows();
    const open = this.selectedRow();
    const list = open && !rows.some((r) => r.propertyId === open.propertyId) ? [open, ...rows] : rows;
    return list.map((r) => ({ value: r.propertyId, label: r.propertyLabel }));
  });

  /** Result row (status + summary) of the property that is open below. */
  readonly selectedRow = computed(() => {
    const id = this.selectedPropertyId();
    return this.allJobRows().find((r) => r.propertyId === id) ?? null;
  });

  readonly statusCounts = computed(() => {
    const rows = this.allJobRows();
    return {
      all: rows.length,
      pass: rows.filter((r) => r.status === 'pass').length,
      warning: rows.filter((r) => r.status === 'warning').length,
      error: rows.filter((r) => r.status === 'error' || r.status === 'blocked').length,
    };
  });

  ngOnInit(): void {
    this.route.paramMap.subscribe((params) => {
      const id = params.get('moduleId');
      if (id) {
        this.activeModuleId.set(id);
      }
    });
  }

  constructor() {
    void this.session.initialize().then(() => {
      this.withData.set(this.session.modulesWithData());
      const first = this.batch.properties()[0];
      if (first) {
        this.selectedPropertyId.set(first.id);
        void this.ensureRuntimeForSelection();
      }
    });
  }

  private resolveInitialModuleId(): string {
    const fromParam = this.route.snapshot.paramMap.get('moduleId');
    if (fromParam) {
      return fromParam;
    }
    const fromQuery = this.route.snapshot.queryParamMap.get('module');
    if (fromQuery) {
      return fromQuery;
    }
    const fromBatch = this.batch.lastValidatedModuleId();
    if (fromBatch) {
      return fromBatch;
    }
    return (
      this.session.lastRunModules()[0] ??
      this.session.modulesWithData()[0] ??
      this.session.selectedModules()[0]?.id ??
      'property'
    );
  }

  hasData(moduleId: string): boolean {
    if (this.multiProperty()) {
      const pid = this.selectedPropertyId();
      if (!pid) {
        return false;
      }
      return (
        this.batch.validatedModuleIdsForProperty(pid).includes(moduleId) ||
        !!this.batch.jobResults()[jobKey(pid, moduleId)]
      );
    }
    return this.withData().includes(moduleId);
  }

  selectModule(id: string): void {
    this.activeModuleId.set(id);
  }

  selectProperty(id: string): void {
    this.selectedPropertyId.set(id);
    void this.ensureRuntimeForSelection();
  }

  openModuleForJob(propertyId: string, moduleId: string): void {
    this.selectedPropertyId.set(propertyId);
    this.activeModuleId.set(moduleId);
    void this.ensureRuntimeForSelection();
  }

  async ensureRuntimeForSelection(): Promise<void> {
    const pid = this.selectedPropertyId();
    if (!pid || !this.multiProperty()) {
      return;
    }
    this.gridRestoring.set(true);
    try {
      await this.batch.ensurePropertyRuntimeForView(pid);
      this.runtimeRevision.update((n) => n + 1);
    } finally {
      this.gridRestoring.set(false);
    }
  }

  async exportCurrent(): Promise<void> {
    this.exportMessage.set(null);
    const id = this.activeModuleId();
    const layout = REALPAGE_MODULE_SHEET_LAYOUTS.find((l) => l.moduleId === id);
    if (!layout) {
      return;
    }

    if (this.multiProperty()) {
      const pid = this.selectedPropertyId();
      if (!pid) {
        return;
      }
      const result = await this.batch.exportPropertyModules(pid, [id]);
      if (!result.ok) {
        this.exportMessage.set(result.message.replace(/\n/g, ' '));
        return;
      }
      const prop = this.batch.properties().find((p) => p.id === pid);
      const prefix = prop ? propertyExportFolderName(prop) : 'Property';
      downloadBlob(result.blob, `${prefix}_${exportFileNameFor(layout)}`);
      this.exportMessage.set(`Downloaded ${exportFileNameFor(layout)} for ${prefix}.`);
      return;
    }

    const blob = await this.session.exportModules([id]);
    if (!blob) {
      this.exportMessage.set('Export failed. Run validation for this module, then try again.');
      return;
    }
    this.download(blob, exportFileNameFor(layout));
    this.exportMessage.set(`Downloaded ${exportFileNameFor(layout)}.`);
  }

  async exportAllProperties(): Promise<void> {
    this.exportMessage.set(null);
    const result = await this.batch.exportPropertiesToFolder();
    if (!result.ok) {
      this.exportMessage.set(result.message);
      return;
    }
    let msg = result.usedFolderPicker
      ? `Saved ${result.fileCount} module report(s) under "${result.exportFolderName ?? 'selected folder'}" (${result.count} property subfolder(s)). Open that folder in File Explorer to view files.`
      : `Downloaded ${result.fileCount} module report file(s) for ${result.count} propert${result.count === 1 ? 'y' : 'ies'}.`;
    if (result.warnings?.length) {
      msg += ` Some files had issues: ${result.warnings.slice(0, 2).join('; ')}`;
    }
    if (result.failed?.length) {
      msg += ` Failed properties: ${result.failed.map((f) => `${f.code} (${f.message})`).join('; ')}.`;
    }
    if (result.skipped?.length) {
      msg += ` Not exported (no validated module): ${result.skipped.join(', ')}.`;
    }
    this.exportMessage.set(msg);
  }

  async exportCurrentPropertyWorkbook(): Promise<void> {
    this.exportMessage.set(null);
    const pid = this.selectedPropertyId();
    if (!pid) {
      return;
    }
    this.batch.exportBusy.set(true);
    this.batch.exportStatus.set('Choose a folder for export…');
    let root: Awaited<ReturnType<typeof pickExportDirectory>> = null;
    try {
      root = await pickExportDirectory();
    } finally {
      if (!root) {
        this.batch.exportBusy.set(false);
        this.batch.exportStatus.set(null);
      }
    }
    if (!root && typeof window !== 'undefined' && window.showDirectoryPicker) {
      this.exportMessage.set('Export cancelled.');
      return;
    }
    this.batch.exportBusy.set(true);
    this.batch.exportStatus.set('Exporting module reports…');
    let result: Awaited<ReturnType<typeof this.batch.exportPropertyModuleFiles>>;
    try {
      result = await this.batch.exportPropertyModuleFiles(pid, root);
    } finally {
      this.batch.exportBusy.set(false);
      this.batch.exportStatus.set(null);
    }
    if (!result.ok) {
      this.exportMessage.set(result.message.replace(/\n/g, ' '));
      return;
    }
    const prop = this.batch.properties().find((p) => p.id === pid);
    const folder = prop ? propertyExportFolderName(prop) : 'Property';
    this.exportMessage.set(
      root
        ? `Saved ${result.fileCount} report file(s) under ${folder}/.`
        : `Downloaded ${result.fileCount} report file(s) for ${folder}.`,
    );
  }

  async exportAll(): Promise<void> {
    if (this.multiProperty()) {
      await this.exportAllProperties();
      return;
    }
    this.download(await this.session.exportModules(this.withData()), 'ValidationReport.xlsx');
  }

  private download(blob: Blob | null, fileName: string): void {
    if (!blob) {
      return;
    }
    downloadBlob(blob, fileName);
  }
}
