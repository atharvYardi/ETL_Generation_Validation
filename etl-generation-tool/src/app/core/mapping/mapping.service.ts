import { Injectable, computed, inject, signal } from '@angular/core';
import * as XLSX from 'xlsx';
import { CellValue } from '../models/etl.models';
import { SheetSpec } from '../export/xlsx-writer';
import { CoaService } from '../coa/coa.service';
import { ExportService } from '../services/export.service';
import { ToastService } from '../services/toast.service';
import { MAPPING_SETS, MappingRow, MappingSetDef } from './mapping.models';
import { MappingIssue, validateMapping } from './mapping-validator';
import { REALPAGE_MAPPING_SETS } from '../etl/realpage/realpage-mapping';
import { EtlSource } from '../etl/sources/etl-source';
import { EtlSourceService } from '../services/etl-source.service';

/** MRI BostonPost keeps its original storage key; RealPage has a store of its own, so editing one never changes the other. */
const STORAGE_KEYS: Record<EtlSource, string> = {
  'mri-boston-post': 'etl-generation-tool.mappings.v1',
  realpage: 'etl-generation-tool.mappings.realpage.v1',
};

const SETS: Record<EtlSource, MappingSetDef[]> = { 'mri-boston-post': MAPPING_SETS, realpage: REALPAGE_MAPPING_SETS };

type Store = Record<string, MappingRow[]>;

/** Centralised source-to-Voyager mapping store: edit, save, import/export, validate. One store per ETL source; the selected source is the one shown and edited. */
@Injectable({ providedIn: 'root' })
export class MappingService {
  private readonly exporter = inject(ExportService);
  private readonly toast = inject(ToastService);
  private readonly coa = inject(CoaService);
  private readonly sourceSvc = inject(EtlSourceService);

  /** Mapping sets of the selected ETL source. */
  get sets(): MappingSetDef[] {
    return SETS[this.sourceSvc.source()];
  }

  private readonly stores: Record<EtlSource, ReturnType<typeof signal<Store>>> = {
    'mri-boston-post': signal<Store>(this.load('mri-boston-post')),
    realpage: signal<Store>(this.load('realpage')),
  };
  private get _rows() {
    return this.stores[this.sourceSvc.source()];
  }
  readonly rows = computed(() => this.stores[this.sourceSvc.source()]());
  /** Rows changed since the last save. */
  readonly dirty = signal(false);

  readonly issues = computed<MappingIssue[]>(() => this.sets.flatMap((s) => validateMapping(s, this.rows()[s.id] ?? [])));

  private defaults(source: EtlSource): Store {
    return Object.fromEntries(SETS[source].map((s) => [s.id, s.defaults.map((r) => ({ ...r, flags: { ...r.flags } }))]));
  }

  private load(source: EtlSource): Store {
    const base = this.defaults(source);
    try {
      const raw = typeof localStorage !== 'undefined' ? localStorage.getItem(STORAGE_KEYS[source]) : null;
      if (raw) return { ...base, ...(JSON.parse(raw) as Store) };
    } catch {
      /* corrupt storage: fall back to defaults */
    }
    return base;
  }

  rowsOf(setId: string): MappingRow[] {
    return this.rows()[setId] ?? [];
  }

  /** Rows of one source's set, for the run (the run uses the source it was started with, not the one shown). */
  rowsFor(source: EtlSource, setId: string): MappingRow[] {
    return this.stores[source]()[setId] ?? [];
  }

  setsFor(source: EtlSource): MappingSetDef[] {
    return SETS[source];
  }

  issuesOf(setId: string): MappingIssue[] {
    return this.issues().filter((i) => i.setId === setId);
  }

  setRows(setId: string, rows: MappingRow[]): void {
    this._rows.update((s) => ({ ...s, [setId]: rows }));
    this.dirty.set(true);
  }

  updateRow(setId: string, index: number, patch: Partial<Omit<MappingRow, 'flags'>> & { flags?: Record<string, string> }): void {
    const rows = this.rowsOf(setId).map((r, i) => (i === index ? { ...r, ...patch, flags: { ...r.flags, ...(patch.flags ?? {}) } } : r));
    this.setRows(setId, rows);
  }

  addRow(set: MappingSetDef): void {
    const flags = Object.fromEntries(set.flags.map((f) => [f.key, f.options[0] ?? '']));
    this.setRows(set.id, [...this.rowsOf(set.id), { source: '', target: '', flags }]);
  }

  removeRow(setId: string, index: number): void {
    this.setRows(setId, this.rowsOf(setId).filter((_, i) => i !== index));
  }

  resetSet(setId: string): void {
    const def = this.sets.find((s) => s.id === setId)!;
    this.setRows(setId, def.defaults.map((r) => ({ ...r, flags: { ...r.flags } })));
  }

  /** Persist to the browser. Saving with validation errors is allowed but warned, so work in progress is not lost. */
  save(): boolean {
    if (this.issues().length > 0) {
      this.toast.warning('Mappings saved with validation errors. Fix them before generating the dependent ETLs.');
    }
    try {
      localStorage.setItem(STORAGE_KEYS[this.sourceSvc.source()], JSON.stringify(this._rows()));
      this.dirty.set(false);
      this.toast.success('Mappings saved.');
      return true;
    } catch {
      this.toast.error('Could not save mappings in this browser.');
      return false;
    }
  }

  // ---- export / import ----

  private sheetFor(set: MappingSetDef): SheetSpec {
    const head: CellValue[] = [set.sourceLabel, set.targetLabel, ...set.flags.map((f) => f.label)];
    return {
      name: set.title,
      widths: [34, 34, ...set.flags.map(() => 26)],
      aoa: [head, ...this.rowsOf(set.id).map((r) => [r.source, r.target, ...set.flags.map((f) => r.flags[f.key] ?? '')] as CellValue[])],
    };
  }

  /** Mapping Report: every set, plus a validation sheet. */
  async exportReport(): Promise<void> {
    const issues = this.issues();
    const validation: SheetSpec = {
      name: 'Validation',
      widths: [28, 8, 18, 90],
      aoa: [
        ['Mapping Set', 'Row', 'Type', 'Message'],
        ...issues.map((i) => [this.sets.find((s) => s.id === i.setId)?.title ?? i.setId, i.rowIndex >= 0 ? i.rowIndex + 1 : '', i.kind, i.message] as CellValue[]),
        ...this.coa.issues().map((i) => ['COA Mapping', i.row + 1, 'Error', i.message] as CellValue[]),
      ],
    };
    await this.exporter.exportSheets('ETL_Mapping_Report.xlsx', [...this.sets.map((s) => this.sheetFor(s)), this.coa.sheet(), validation]);
  }

  exportJson(): void {
    const blob = new Blob([JSON.stringify({ version: 1, mappings: this._rows() }, null, 2)], { type: 'application/json' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'etl-mappings.json';
    a.click();
    setTimeout(() => URL.revokeObjectURL(url), 10_000);
  }

  /** Import .json (exported above) or .xlsx (sheets named like the mapping sets, same columns as the report). */
  async importFile(file: File): Promise<void> {
    try {
      if (/\.json$/i.test(file.name)) {
        const parsed = JSON.parse(await file.text()) as { mappings?: Store };
        if (!parsed.mappings) throw new Error('Not an ETL mapping file.');
        this.merge(parsed.mappings);
      } else {
        const wb = XLSX.read(await file.arrayBuffer(), { type: 'array' });
        const next: Store = {};
        for (const set of this.sets) {
          const ws = wb.Sheets[set.title];
          if (!ws) continue;
          const aoa = XLSX.utils.sheet_to_json<unknown[]>(ws, { header: 1, defval: '' });
          next[set.id] = aoa.slice(1)
            .filter((r) => String(r[0] ?? '').trim() !== '' || String(r[1] ?? '').trim() !== '')
            .map((r) => ({
              source: String(r[0] ?? '').trim(),
              target: String(r[1] ?? '').trim(),
              flags: Object.fromEntries(set.flags.map((f, i) => [f.key, String(r[2 + i] ?? '').trim()])),
            }));
        }
        if (Object.keys(next).length === 0) throw new Error('No mapping sheets found. Sheet names must match the mapping set titles.');
        this.merge(next);
      }
      this.toast.success(`Imported mappings from ${file.name}.`);
    } catch (e) {
      this.toast.error(`Import failed: ${e instanceof Error ? e.message : e}`);
    }
  }

  private merge(incoming: Store): void {
    const known = new Set(this.sets.map((s) => s.id));
    this._rows.update((s) => {
      const next = { ...s };
      for (const [id, rows] of Object.entries(incoming)) if (known.has(id) && Array.isArray(rows)) next[id] = rows;
      return next;
    });
    this.dirty.set(true);
  }
}
