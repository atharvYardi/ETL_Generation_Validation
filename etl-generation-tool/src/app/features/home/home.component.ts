import { ChangeDetectionStrategy, Component, computed, effect, inject, untracked } from '@angular/core';
import { RouterLink } from '@angular/router';
import { DASHBOARD_MODULE_IDS, SHARED_SOURCES, moduleById } from '../../core/etl/module-registry';
import { ModuleDef, ModuleId, SharedSource } from '../../core/models/etl.models';
import { EtlStateService } from '../../core/services/etl-state.service';
import { ExportService } from '../../core/services/export.service';
import { LayoutService } from '../../core/layout/layout.service';
import { ToastService } from '../../core/services/toast.service';
import { PropertyGroupsComponent } from '../../shared/property-groups.component';
import { PropertySummaryComponent } from '../../shared/property-summary.component';
import { PickedInput, UploadCardComponent } from '../../shared/upload-card.component';

/**
 * Dashboard = the Main_Filter sheet: the Property Matrix and Compliance Workbook folders are uploaded once here,
 * the ETL objects are ticked, and the selected modules are opened (or run) from here.
 */
@Component({
  selector: 'etl-home',
  imports: [RouterLink, UploadCardComponent, PropertyGroupsComponent, PropertySummaryComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  templateUrl: './home.component.html',
  styleUrl: './home.component.scss',
})
export class HomeComponent {
  protected readonly state = inject(EtlStateService);
  private readonly exporter = inject(ExportService);
  private readonly toast = inject(ToastService);
  protected readonly layout = inject(LayoutService);

  protected readonly sources: { kind: SharedSource; def: (typeof SHARED_SOURCES)[SharedSource] }[] = [
    // short names and no helper text on the Dashboard (display only)
    { kind: 'matrix', def: { ...SHARED_SOURCES.matrix, label: 'Property Matrix', hint: '' } },
    { kind: 'compliance', def: { ...SHARED_SOURCES.compliance, label: 'Compliance Workbook', hint: '' } },
  ];

  /** Display only: icon and short name of each ETL card. */
  private static readonly CARD: Partial<Record<ModuleId, { icon: string; label?: string }>> = {
    property: { icon: '🏢' },
    'property-sources': { icon: '🔗' },
    building: { icon: '🏗' },
    unit: { icon: '🚪' },
    'unit-type': { icon: '📋' },
    'unit-type-charges': { icon: '💲', label: 'Unit Charges' },
    'results-reasons': { icon: '📊' },
  };
  protected iconOf(m: ModuleDef): string {
    return HomeComponent.CARD[m.id]?.icon ?? '📄';
  }
  protected labelOf(m: ModuleDef): string {
    return HomeComponent.CARD[m.id]?.label ?? m.title;
  }
  protected readonly objects: ModuleDef[] = DASHBOARD_MODULE_IDS.map((id) => moduleById(id)!);
  protected readonly emptyFiles: File[] = [];

  /** Selected objects, in Main_Filter order. */
  protected readonly selectedModules = computed(() => this.objects.filter((m) => this.state.selected().includes(m.id)));
  protected readonly runnable = computed(() => {
    this.state.shared();
    return this.selectedModules().filter((m) => this.state.canRun(m.id));
  });
  protected readonly generated = computed(() => this.objects.filter((m) => this.state.modules()[m.id].result).length);

  /** Display only: the 3-step bar (Upload Files, Select ETLs, Generate) shows which step is done and which one is next. */
  protected readonly steps = computed(() => {
    const shared = this.state.shared();
    const uploaded = this.sources.some((s) => (shared[s.kind]?.files?.length ?? 0) > 0);
    const picked = this.selectedModules().length > 0;
    const done = this.generated() > 0;
    const flags = [uploaded, uploaded && picked, done];
    const next = flags.findIndex((f) => !f);
    return [
      { n: 1, label: 'Upload Files', icon: '⬆' },
      { n: 2, label: 'Select ETLs', icon: '☑' },
      { n: 3, label: 'Generate', icon: '⚡' },
    ].map((s, i) => ({ ...s, done: flags[i], active: i === next }));
  });
  /** Why Generate is disabled (tooltip only). */
  protected readonly generateTitle = computed(() => {
    if (this.selectedModules().length === 0) return 'Select at least one ETL';
    if (this.runnable().length === 0) return this.skipped()[0] ? `${this.skipped()[0].title}: ${this.skipped()[0].reason}` : 'Upload your files first';
    return 'Create the selected ETL files';
  });

  protected isSelected(id: ModuleId): boolean {
    return this.state.selected().includes(id);
  }

  protected toggle(id: ModuleId): void {
    this.state.toggleSelected(id);
  }

  protected selectAll(on: boolean): void {
    this.state.selected.set(on ? this.objects.map((m) => m.id) : []);
  }

  protected onPicked(kind: SharedSource, p: PickedInput): void {
    this.state.setShared(kind, p.files, p.name);
  }

  protected onCleared(kind: SharedSource): void {
    this.state.clearShared(kind);
  }
  /** Selected modules that will be skipped, with the reason (not ported, files missing). */
  protected readonly skipped = computed(() => {
    this.state.shared();
    this.state.modules();
    return this.selectedModules()
      .filter((m) => !this.state.canRun(m.id))
      .map((m) => ({ title: m.title, reason: this.state.runBlockers(m.id)[0] ?? '' }));
  });

  protected readonly grouping = computed(() => this.state.propertyGroups('shared'));
  protected readonly sourceLabels = Object.fromEntries(Object.values(SHARED_SOURCES).map((s) => [s.id, s.label]));
  protected readonly batch = this.state.batch;
  /** Per property: ETLs generated so far across the Dashboard modules. */
  protected readonly summary = computed(() => {
    this.state.modules();
    return this.state.propertySummary(this.objects.map((m) => m.id));
  });
  protected readonly exportProgress = this.exporter.exportProgress;

  /** Progress text of the module that is running now ("Processing Property 3 of 15: …"). */
  protected readonly current = computed(() => {
    for (const m of this.objects) {
      const s = this.state.modules()[m.id];
      if (s.status === 'running') return s.progress;
    }
    return null;
  });

  constructor() {
    effect(() => {
      this.state.shared();
      this.layout.activeLayout(); // a different client layout can change which property a file belongs to
      untracked(() => void this.state.refreshSharedScan());
    });
  }

  protected async runSelected(): Promise<void> {
    const ids = this.runnable().map((m) => m.id);
    if (ids.length === 0) {
      const why = this.skipped()[0];
      this.toast.warning(why ? `Nothing to run. ${why.title}: ${why.reason}` : 'Select at least one ETL object.');
      return;
    }
    const ok = await this.state.runModules(ids);
    const skipped = this.skipped();
    const props = this.summary().length;
    const note = skipped.length > 0 ? ` ${skipped.length} selected module(s) were skipped (${skipped.map((s) => s.title).join(', ')}).` : '';
    if (ok === ids.length) this.toast.success(`Run finished: ${ok} module(s), ${props} propert${props === 1 ? 'y' : 'ies'}.${note}`);
    else this.toast.warning(`Run finished: ${ok} of ${ids.length} module(s) succeeded, ${props} propert${props === 1 ? 'y' : 'ies'}.${note}`);
  }

  protected downloadAll(): Promise<string[]> {
    return this.exporter.exportAllEtls();
  }

  protected pct(p: { done: number; total: number } | null): number {
    return p && p.total > 0 ? Math.min(100, Math.round((p.done / p.total) * 100)) : 0;
  }
}
