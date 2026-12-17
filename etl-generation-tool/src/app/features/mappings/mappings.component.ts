import { ChangeDetectionStrategy, Component, computed, inject, signal } from '@angular/core';
import { MappingService } from '../../core/mapping/mapping.service';
import { MappingSetDef, targetOptions } from '../../core/mapping/mapping.models';

@Component({
  selector: 'etl-mappings',
  changeDetection: ChangeDetectionStrategy.OnPush,
  templateUrl: './mappings.component.html',
  styleUrl: './mappings.component.scss',
})
export class MappingsComponent {
  protected readonly svc = inject(MappingService);

  protected readonly activeId = signal(this.svc.sets[0].id);
  protected readonly active = computed<MappingSetDef>(() => this.svc.sets.find((s) => s.id === this.activeId()) ?? this.svc.sets[0]);
  protected readonly rows = computed(() => this.svc.rows()[this.activeId()] ?? []);
  protected readonly issues = computed(() => this.svc.issues().filter((i) => i.setId === this.activeId()));
  protected readonly options = computed(() => targetOptions(this.active()));
  protected readonly showPreview = signal(true);

  protected issueCount(id: string): number {
    return this.svc.issues().filter((i) => i.setId === id).length;
  }

  protected rowIssues(index: number): string[] {
    return this.issues().filter((i) => i.rowIndex === index).map((i) => i.message);
  }

  protected setLevelIssues(): string[] {
    return this.issues().filter((i) => i.rowIndex === -1).map((i) => i.message);
  }

  /** Preview of an ETL sheet: each target column, the source mapped to it and whether it is required. */
  protected readonly preview = computed(() => {
    const set = this.active();
    const rows = this.rows();
    if (set.etlSheet) {
      const bySource = new Map<string, string[]>();
      for (const r of rows) {
        const k = r.target.trim().toLowerCase();
        if (!k) continue;
        bySource.set(k, [...(bySource.get(k) ?? []), r.source.trim()]);
      }
      return this.options().map((target) => {
        const sources = (bySource.get(target.toLowerCase()) ?? []).filter((s) => s !== '');
        const mapped = bySource.has(target.toLowerCase());
        return {
          target,
          source: sources.join(', '),
          required: set.requiredTargets.some((r) => r.toLowerCase() === target.toLowerCase()),
          state: sources.length ? 'mapped' : mapped ? 'derived' : 'unmapped',
        };
      });
    }
    return rows.filter((r) => r.source.trim() || r.target.trim()).map((r) => ({
      target: r.target,
      source: r.source,
      required: set.requiredTargets.some((q) => q.toLowerCase() === r.target.trim().toLowerCase()),
      state: r.source.trim() && r.target.trim() ? 'mapped' : 'unmapped',
    }));
  });

  protected onText(index: number, field: 'source' | 'target', ev: Event): void {
    this.svc.updateRow(this.activeId(), index, { [field]: (ev.target as HTMLInputElement).value });
  }

  protected onFlag(index: number, key: string, ev: Event): void {
    this.svc.updateRow(this.activeId(), index, { flags: { [key]: (ev.target as HTMLSelectElement).value } });
  }

  protected async onImport(ev: Event): Promise<void> {
    const input = ev.target as HTMLInputElement;
    const f = input.files?.[0];
    if (f) await this.svc.importFile(f);
    input.value = '';
  }
}
