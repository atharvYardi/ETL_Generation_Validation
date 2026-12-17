import { ChangeDetectionStrategy, Component, computed, effect, inject, input, signal, untracked } from '@angular/core';
import { FOLDER_SELECT_MODULES } from '../../core/etl/folder-assign';
import { RouterLink } from '@angular/router';
import { SHARED_SOURCES } from '../../core/etl/module-registry';
import { CellValue, ModuleDef, ModuleId, SharedSource } from '../../core/models/etl.models';
import { EtlStateService } from '../../core/services/etl-state.service';
import { EtlSourceService } from '../../core/services/etl-source.service';
import { ExportService } from '../../core/services/export.service';import { mandatoryHeaders } from '../../core/export/xlsx-writer';
import { ToastService } from '../../core/services/toast.service';
import { CellEdit } from '../../core/validation/edit-cell';
import { propertyOfRow } from '../../core/export/property-groups';
import { DataGridComponent } from '../../shared/data-grid.component';
import { DatePickerComponent } from '../../shared/date-picker.component';
import { PropertyGroupsComponent } from '../../shared/property-groups.component';
import { PickedInput, UploadCardComponent } from '../../shared/upload-card.component';

const SETUP_MODULE_IDS = new Set<string>(['property', 'property-sources', 'building', 'unit-type', 'unit-type-charges', 'unit', 'results-reasons']);
@Component({
  selector: 'etl-module-page',
  imports: [RouterLink, DataGridComponent, DatePickerComponent, UploadCardComponent, PropertyGroupsComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  templateUrl: './module-page.component.html',
  styleUrl: './module-page.component.scss',
})
export class ModulePageComponent {
  protected readonly state = inject(EtlStateService);
  private readonly exporter = inject(ExportService);
  private readonly toast = inject(ToastService);
  private readonly etlSource = inject(EtlSourceService);
  /** Route param `modules/:id` (bound by withComponentInputBinding). */
  readonly id = input.required<string>();

  protected readonly def = computed<ModuleDef | undefined>(() => this.state.def(this.id() as ModuleId));
  /** Property & Setup modules (A-G): compact Generate ETL card, Output folder next to its title, no property-code chips. */
  protected readonly isSetup = computed(() => SETUP_MODULE_IDS.has(this.id()));
  /**
   * Generate ETL button on the module page. A-G are run from the Dashboard; the one exception is Unit with AffUnits ticked
   * (AffUnits is made from the Compliance Workbooks, and its Rent Roll / SSN uploads live on this page).
   */
  protected readonly showRun = computed(() => !this.isSetup() || (this.id() === 'unit' && (this.state.objectsOn()['affunits'] ?? false)));
  protected readonly ms = computed(() => this.state.modules()[this.id() as ModuleId]);
  /** The top card is only drawn when it has something to show (a module with no uploads, options or Generate button has no card). */
  protected readonly showCard = computed(
    () =>
      this.inputs().length > 0 ||
      this.objects().length > 0 ||
      this.has50059() ||
      this.settings().length > 0 ||
      this.showRun() ||
      this.missingShared().length > 0 ||
      this.blockers().length > 0 ||
      this.ms().status === 'running' ||
      !!this.ms().error ||
      this.is50059Mode(),
  );
  protected readonly canRun = computed(() => {
    this.state.modules();
    this.state.shared();
    this.state.is50059();
    this.state.objectsOn();
    return this.state.canRun(this.id() as ModuleId);
  });

  protected readonly emptyFiles: File[] = [];

  /** Inputs that apply now (50059 / AffUnits sections appear only when their condition holds). */
  protected readonly inputs = computed(() => {
    this.state.is50059();
    this.state.objectsOn();
    return this.state.visibleInputs(this.id() as ModuleId);
  });
  protected readonly has50059 = computed(() => this.def()?.inputs.some((i) => i.when?.includes('50059')) ?? false);
  protected readonly objects = computed(() => this.def()?.objects ?? []);
  /** Resident with the 50059 box ticked: only the 50059 uploads are shown. */
  protected readonly available = computed(() => {
    this.state.is50059();
    return this.state.available(this.id() as ModuleId);
  });
  protected readonly is50059Mode = computed(() => this.id() === 'resident' && this.state.is50059());
  protected readonly missingShared = computed(() => {
    this.state.shared();
    return this.state.missingShared(this.id() as ModuleId);
  });

  protected sharedLabel(k: SharedSource): string {
    return SHARED_SOURCES[k].label;
  }
  protected readonly activeTable = signal(0);
  protected readonly propertySearch = signal('');
  /** Key (lower-case code) of the property tab the user clicked; null = the first one. */
  protected readonly selectedProperty = signal<string | null>(null);

  constructor() {
    // switching module resets the per-page view state
    effect(() => {
      this.id();
      this.activeTable.set(0);
      this.propertySearch.set('');
      this.selectedProperty.set(null);
    });
    // Property-wise grouping preview: refreshed whenever the files (or the options that decide which files count) change.
    effect(() => {
      const id = this.id() as ModuleId;
      this.state.modules()[id]?.inputs;
      this.state.shared();
      this.state.matrixLookup();
      this.state.limitPropertyToCompliance();
      this.state.is50059();
      this.state.objectsOn();
      untracked(() => void this.state.refreshScan(id));
    });
  }

  /** Why Generate ETL is disabled (empty = enabled). */
  protected readonly blockers = computed(() => {
    this.state.modules();
    this.state.shared();
    this.state.is50059();
    this.state.objectsOn();
    return this.state.runBlockers(this.id() as ModuleId);
  });

  /** Module settings (Property Code, Go Live Date ...) with their current values. */
  protected readonly settings = computed(() => {
    const id = this.id() as ModuleId;
    this.state.optionValues();
    this.state.is50059();
    this.state.objectsOn();
    this.def();
    return this.state.visibleOptions(id).map((o) => ({ ...o, value: this.state.optionValue(id, o.id) }));
  });

  protected setOption(optionId: string, value: string): void {
    this.state.setOption(this.id() as ModuleId, optionId, value);
  }

  protected readonly grouping = computed(() => this.state.propertyGroups(this.id()));

  /** Input id -> label, for the grouping panel. */
  protected readonly inputLabels = computed(() => Object.fromEntries((this.def()?.inputs ?? []).map((i) => [i.id, i.label])));

  /** Per property: ETL files and rows generated. */
  protected readonly summary = computed(() => {
    this.state.modules();
    return this.state.propertySummary([this.id() as ModuleId]);
  });

  protected readonly exportProgress = this.exporter.exportProgress;
  protected readonly lastExport = this.exporter.lastExport;

  /**
   * Row positions of every property in every ETL sheet of the result (key = lower-cased property code, like the export folders).
   * Built once per result; only the rows of the selected property are ever handed to the grid.
   */
  private readonly index = computed(() => {
    const map = new Map<string, { code: string; rowsByTable: number[][]; total: number }>();
    const r = this.ms()?.result;
    if (!r) return map;
    r.tables.forEach((t, ti) => {
      const pi = t.headers.findIndex((h) => h.toLowerCase() === 'property_code');
      for (let i = 0; i < t.rows.length; i++) {
        const code = propertyOfRow(t, i, pi);
        const k = code.toLowerCase();
        let p = map.get(k);
        if (!p) map.set(k, (p = { code, rowsByTable: r.tables.map(() => [] as number[]), total: 0 }));
        p.rowsByTable[ti].push(i);
        p.total++;
      }
    });
    return map;
  });

  /** One tab per property code that has generated rows. */
  protected readonly properties = computed(() =>
    [...this.index()].map(([key, p]) => ({ key, code: p.code, rows: p.total })).sort((a, b) => a.code.localeCompare(b.code, undefined, { numeric: true })),
  );

  protected readonly filteredProperties = computed(() => {
    const q = this.propertySearch().trim().toLowerCase();
    return q ? this.properties().filter((p) => p.code.toLowerCase().includes(q)) : this.properties();
  });

  /** The property tab that is open (the first one until the user picks another). */
  protected readonly activeProperty = computed(() => {
    const list = this.properties();
    const key = this.selectedProperty();
    return list.find((p) => p.key === key) ?? list[0] ?? null;
  });

  protected readonly activeKey = computed(() => this.activeProperty()?.key ?? '');

  /** ETL files the open property got: the sheets of this module that have rows for it. */
  protected readonly propertyFiles = computed(() => {
    const ap = this.activeProperty();
    const r = this.ms()?.result;
    if (!ap || !r) return [] as { index: number; file: string; rows: number }[];
    const p = this.index().get(ap.key)!;
    const outputs = this.def()?.outputFiles ?? [];
    // Charges & Prepayments always shows both of its ETLs (FinCharges and FinPrePayments); an empty one says why below the tabs
    const both = this.id() === 'charges-prepayments';
    return r.tables.flatMap((t, i) => (p.rowsByTable[i].length > 0 || both ? [{ index: i, file: outputs[i] ?? t.sheet, rows: p.rowsByTable[i].length }] : []));
  });

  /** Why the open ETL has no rows (the module's own explanation from the run log), or ''. */
  protected readonly emptyReason = computed(() => {
    const t = this.table();
    if (!t || this.view().rows.length > 0) return '';
    return (this.ms()?.result?.log ?? []).find((l) => l.startsWith(`${t.sheet} is empty`)) ?? '';
  });

  protected readonly activeTableIndex = computed(() => {
    const files = this.propertyFiles();
    return files.find((f) => f.index === this.activeTable())?.index ?? files[0]?.index ?? 0;
  });

  protected readonly table = computed(() => this.ms()?.result?.tables[this.activeTableIndex()] ?? null);
  /** Mandatory columns of the open ETL sheet (highlighted like the macro workbook). */
  protected readonly mandatoryCols = computed(() => mandatoryHeaders(this.etlSource.source(), this.table()?.sheet ?? ''));

  /** Rows shown in the grid: only the open property, only the open ETL file. */
  protected readonly view = computed(() => {
    const t = this.table();
    const ap = this.activeProperty();
    if (!t || !ap) return { rows: [] as CellValue[][], numbers: [] as number[] };
    const idx = this.index().get(ap.key)?.rowsByTable[this.activeTableIndex()] ?? [];
    return { rows: idx.map((i) => t.rows[i]), numbers: idx.map((i) => i + 3) };
  });

  protected readonly moduleErrors = computed(() => {
    const t = this.table();
    const issues = this.ms()?.result?.issues ?? [];
    return t ? issues.filter((e) => e.sheet.toLowerCase() === t.sheet.toLowerCase()) : issues;
  });

  protected readonly errorCells = computed(() => new Set(this.moduleErrors().filter((e) => e.row > 0).map((e) => `${e.row}|${e.column.toLowerCase()}`)));

  protected onCellEdit(e: CellEdit): void {
    // a row typed into the empty last row belongs to the property tab that is open
    this.state.editCell(this.id() as ModuleId, this.activeTableIndex(), e.isNew ? { ...e, property: this.activeProperty()?.code } : e);
  }

  protected pct(): number {
    const p = this.ms()?.progress;
    return p && p.total > 0 ? Math.min(100, Math.round((p.done / p.total) * 100)) : 0;
  }

  protected onPicked(inputId: string, p: PickedInput): void {
    this.state.setInput(this.id() as ModuleId, inputId, p.files, p.name);
  }

  /** Something to clear: a generated ETL (or its error). */
  protected readonly canClear = computed(() => {
    const s = this.ms();
    return s.status !== 'running' && (!!s.result || !!s.error);
  });

  /** Clears only the generated ETL data; uploads and settings stay. */
  protected clearModule(): void {
    this.state.clearResult(this.id() as ModuleId);
    this.selectedProperty.set(null);
    this.activeTable.set(0);
    this.toast.info(`${this.def()?.title ?? 'ETL'} ETL cleared.`);
  }

  protected onCleared(inputId: string): void {
    this.state.clearInput(this.id() as ModuleId, inputId);
  }

  protected async run(): Promise<void> {
    const ok = await this.state.run(this.id() as ModuleId);
    const r = this.ms().result;
    if (ok && r) {
      const rows = r.tables.reduce((n, t) => n + t.rows.length, 0);
      const props = this.summary();
      const shown = props.slice(0, 4).map((p) => `${p.code}: ${p.files.length} ETL${p.files.length === 1 ? '' : 's'}`).join(' · ');
      const more = props.length > 4 ? ` · +${props.length - 4} more` : '';
      const head = `${this.def()?.title}: ${props.length} propert${props.length === 1 ? 'y' : 'ies'}, ${rows} row(s) generated`;
      if (r.issues.length > 0) this.toast.warning(`${head} with ${r.issues.length} validation issue(s). ${shown}${more}`);
      else this.toast.success(`${head}. ${shown}${more}`);
    } else if (this.ms().error) {
      this.toast.error(this.ms().error!);
    }
  }

  protected selectProperty(key: string): void {
    this.selectedProperty.set(key);
  }

  /** Every property of this ETL (unchanged behaviour). */
  protected download(): Promise<string[]> {
    return this.exporter.exportModule(this.id() as ModuleId);
  }

  /** Only the ETL files of the property tab that is open. */
  protected downloadProperty(): Promise<string[]> {
    const ap = this.activeProperty();
    return ap ? this.exporter.exportModuleProperty(this.id() as ModuleId, ap.code) : Promise.resolve([]);
  }

  protected chooseFolder(): Promise<void> {
    return this.exporter.chooseOutputFolder();
  }

  // ---- "Select Folder" (Resident, Roommate, Lease Charges, Security Deposit, Charges & Prepayments) ----

  /** These five modules get a "Select folder" button on each of their upload cards (the folder is kept per module and per upload). */
  protected readonly hasFolderSelect = computed(() => FOLDER_SELECT_MODULES.has(this.id() as ModuleId));

  protected seconds(ms: number | null): string {
    return ms === null ? '' : (ms / 1000).toFixed(ms < 1000 ? 2 : 1) + 's';
  }
}
