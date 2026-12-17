import { Injectable, WritableSignal, computed, inject, signal } from '@angular/core';
import * as XLSX from 'xlsx';
import { CellValue } from '../models/etl.models';
import { SheetSpec } from '../export/xlsx-writer';
import { ExportService } from '../services/export.service';
import { ToastService } from '../services/toast.service';
import { EtlSource } from '../etl/sources/etl-source';
import { EtlSourceService } from '../services/etl-source.service';

/** One COA Mapping row. Description and Type are additions requested for the screen; the workbook sheet has the other four columns. */
export interface CoaRow {
  source: string;
  voyager: string;
  description: string;
  chargeType: string;
  subsidy: '' | 'Yes' | 'No';
  /** MRI BostonPost: Yes / No / blank. RealPage: the free-text Suspense Charge Code (e.g. SUBSUSP). */
  suspense: string;
}

export interface CoaIssue {
  row: number;
  field: 'source' | 'voyager';
  message: string;
}

/** Notes text copied verbatim from 'COA Mapping'!H4:H5. */
export const COA_NOTES = [
  {
    column: 'Is Subsidy Charge Code',
    note: 'If the charge code is a subsidy charge code, select Yes. If it is not, select No or leave it blank.',
  },
  {
    column: 'Is Suspense Charge Code',
    note: 'If the charge Code is Suspense charge code then select Yes, and select No for Prepayment else blank we be treated as an Charge and listed on the FinCharge sheet',
  },
];

export const COA_HEADERS = ['Source Charge Code', 'Voyager Charge Code', 'Charge Description', 'Charge Type', 'Is Subsidy Charge Code', 'Is Suspense Charge Code'];

/** RealPage: "Suspense Charge Code" holds the code itself, not Yes / No ('COA Mapping'!E2 of Aff Implementation Tool_RealPage.xlsm). */
export const COA_HEADERS_REALPAGE = ['Source Charge Code', 'Voyager Charge Code', 'Charge Description', 'Charge Type', 'Is Subsidy Charge Code', 'Suspense Charge Code'];

export const COA_NOTES_REALPAGE = [
  COA_NOTES[0],
  {
    column: 'Suspense Charge Code',
    note: 'Enter the suspense charge code (e.g. SUBSUSP) when a prepayment of this charge is posted to suspense. Leave it blank for a normal charge or prepayment.',
  },
];

/** Separate stores: the MRI BostonPost mapping keeps its original key and is never touched by RealPage. */
const STORAGE_KEYS: Record<EtlSource, string> = { 'mri-boston-post': 'etl-generation-tool.coa.v1', realpage: 'etl-generation-tool.coa.realpage.v1' };
const blank = (): CoaRow => ({ source: '', voyager: '', description: '', chargeType: '', subsidy: '', suspense: '' });
const norm = (s: string) => s.trim().toLowerCase();
const yn = (s: unknown): '' | 'Yes' | 'No' => {
  const v = String(s ?? '').trim().toLowerCase();
  return v === 'yes' || v === 'y' ? 'Yes' : v === 'no' || v === 'n' ? 'No' : '';
};

@Injectable({ providedIn: 'root' })
export class CoaService {
  private readonly exporter = inject(ExportService);
  private readonly toast = inject(ToastService);

  private readonly sourceSvc = inject(EtlSourceService);

  private readonly stores: Record<EtlSource, WritableSignal<CoaRow[]>> = {
    'mri-boston-post': signal<CoaRow[]>(this.load('mri-boston-post')),
    realpage: signal<CoaRow[]>(this.load('realpage')),
  };
  /** Store of the selected ETL source. */
  private get _rows(): WritableSignal<CoaRow[]> {
    return this.stores[this.sourceSvc.source()];
  }
  readonly rows = computed(() => this.stores[this.sourceSvc.source()]());
  readonly dirty = signal(false);

  /** RealPage: the Suspense column is a charge code typed in, not Yes / No. */
  readonly suspenseIsCode = computed(() => this.sourceSvc.source() === 'realpage');
  readonly headers = computed(() => (this.suspenseIsCode() ? COA_HEADERS_REALPAGE : COA_HEADERS));
  readonly notes = computed(() => (this.suspenseIsCode() ? COA_NOTES_REALPAGE : COA_NOTES));

  /** Rows of a given source, for the run (the run uses the source it was started with). */
  filledFor(source: EtlSource): CoaRow[] {
    return this.stores[source]().filter((r) => !this.isBlank(r));
  }

  /** Rows that carry any data (blank rows are ignored, as on the workbook sheet). */
  readonly filled = computed(() => this._rows().filter((r) => !this.isBlank(r)));

  readonly issues = computed<CoaIssue[]>(() => {
    const out: CoaIssue[] = [];
    const seen = new Map<string, number>();
    this._rows().forEach((r, i) => {
      if (this.isBlank(r)) return;
      if (norm(r.source) === '') out.push({ row: i, field: 'source', message: 'Source Charge Code is required.' });
      else {
        const k = norm(r.source);
        const first = seen.get(k);
        if (first !== undefined) out.push({ row: i, field: 'source', message: `Duplicate Source Charge Code "${r.source.trim()}" (also row ${first + 1}).` });
        else seen.set(k, i);
      }
      if (norm(r.voyager) === '') out.push({ row: i, field: 'voyager', message: 'Voyager Charge Code is required.' });
    });
    return out;
  });

  private load(source: EtlSource): CoaRow[] {
    try {
      const raw = typeof localStorage !== 'undefined' ? localStorage.getItem(STORAGE_KEYS[source]) : null;
      if (raw) return (JSON.parse(raw) as CoaRow[]).map((r) => ({ ...blank(), ...r }));
    } catch {
      /* ignore */
    }
    return Array.from({ length: 10 }, blank); // the workbook sheet starts with 10 numbered rows
  }

  private isBlank(r: CoaRow): boolean {
    return !r.source.trim() && !r.voyager.trim() && !r.description.trim() && !r.chargeType.trim() && !r.subsidy && !r.suspense;
  }

  issuesOf(row: number): CoaIssue[] {
    return this.issues().filter((i) => i.row === row);
  }

  update(index: number, patch: Partial<CoaRow>): void {
    this._rows.update((rows) => rows.map((r, i) => (i === index ? { ...r, ...patch } : r)));
    this.dirty.set(true);
  }

  add(count = 1): void {
    this._rows.update((rows) => [...rows, ...Array.from({ length: count }, blank)]);
    this.dirty.set(true);
  }

  remove(index: number): void {
    this._rows.update((rows) => rows.filter((_, i) => i !== index));
    this.dirty.set(true);
  }

  clear(): void {
    this._rows.set(Array.from({ length: 10 }, blank));
    this.dirty.set(true);
  }

  save(): void {
    try {
      localStorage.setItem(STORAGE_KEYS[this.sourceSvc.source()], JSON.stringify(this._rows()));
      this.dirty.set(false);
      if (this.issues().length > 0) this.toast.warning(`COA Mapping saved with ${this.issues().length} validation issue(s).`);
      else this.toast.success('COA Mapping saved.');
    } catch {
      this.toast.error('Could not save the COA Mapping in this browser.');
    }
  }

  sheet(): SheetSpec {
    const rows = this.filled();
    return {
      name: 'COA Mapping',
      widths: [26, 26, 34, 18, 24, 24],
      aoa: [
        this.headers(),
        ...rows.map((r) => [r.source, r.voyager, r.description, r.chargeType, r.subsidy, r.suspense] as CellValue[]),
      ],
    };
  }

  /** COA Mapping.xlsx with the mapping sheet and a Notes sheet. */
  async exportExcel(): Promise<void> {
    await this.exporter.exportSheets('COA_Mapping.xlsx', [
      this.sheet(),
      { name: 'Notes', widths: [28, 110], aoa: [['Column Name', 'Notes'], ...this.notes().map((n) => [n.column, n.note] as CellValue[])] },
    ]);
  }

  /** Accepts this tool's export or the workbook's own 'COA Mapping' layout (headers on row 2, data from row 3). */
  async importFile(file: File): Promise<void> {
    try {
      const wb = XLSX.read(await file.arrayBuffer(), { type: 'array' });
      const name = wb.SheetNames.find((n) => n.trim().toLowerCase() === 'coa mapping') ?? wb.SheetNames[0];
      const aoa = XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets[name], { header: 1, defval: '', raw: false });
      const find = (aliases: string[]): number => {
        for (const row of aoa.slice(0, 6)) {
          const c = row.findIndex((v) => aliases.includes(norm(String(v ?? ''))));
          if (c >= 0) return c;
        }
        return -1;
      };
      const headerRowIdx = aoa.slice(0, 6).findIndex((row) => row.some((v) => norm(String(v ?? '')) === 'source charge code'));
      if (headerRowIdx < 0) throw new Error('Could not find a "Source Charge Code" header in the first rows.');
      const col = {
        source: find(['source charge code']),
        voyager: find(['voyager charge code']),
        description: find(['charge description']),
        chargeType: find(['charge type']),
        subsidy: find(['is subsidy charge code']),
        suspense: find(['is suspense charge code', 'suspense charge code']),
      };
      const cell = (row: unknown[], c: number) => (c >= 0 ? String(row[c] ?? '').trim() : '');
      const rows: CoaRow[] = aoa
        .slice(headerRowIdx + 1)
        .map((row) => ({
          source: cell(row, col.source),
          voyager: cell(row, col.voyager),
          description: cell(row, col.description),
          chargeType: cell(row, col.chargeType),
          subsidy: yn(cell(row, col.subsidy)),
          suspense: this.suspenseIsCode() ? cell(row, col.suspense) : yn(cell(row, col.suspense)),
        }))
        .filter((r) => !this.isBlank(r));
      if (rows.length === 0) throw new Error('No mapping rows found.');
      this._rows.set(rows);
      this.dirty.set(true);
      this.toast.success(`Imported ${rows.length} COA mapping row(s) from ${file.name}.`);
    } catch (e) {
      this.toast.error(`Import failed: ${e instanceof Error ? e.message : e}`);
    }
  }
}
