import * as XLSX from 'xlsx';
import { SheetGrid } from './sheet-grid';

/** A source workbook (one uploaded .xls/.xlsx/.xlsm file) as the macros see it. */
export class SourceBook {
  private readonly cache = new Map<string, SheetGrid>();
  /** Which upload this workbook came from (input id), for modules with more than one source. */
  role?: string;

  constructor(
    readonly name: string,
    private readonly wb: XLSX.WorkBook,
  ) {}

  /**
   * `wanted` limits what is parsed: 'first' = the first sheet, a list = those sheet names (case-insensitive),
   * 'all' = everything. Sheets that were not parsed are reported as missing by `sheet()`.
   */
  static fromBuffer(name: string, buffer: ArrayBuffer, wanted: 'first' | string[] | 'all' = 'all'): SourceBook {
    // No cellDates: SheetJS Date objects are time-zone shifted. Dates are rebuilt from serial + number format in SheetGrid.
    const opts: XLSX.ParsingOptions = { type: 'array', cellText: true, cellNF: true };
    if (wanted !== 'all') {
      // Sheet names first (cheap: no cell parsing), then parse only the sheets that are needed.
      const names = XLSX.read(buffer, { type: 'array', bookSheets: true }).SheetNames;
      const list = wanted === 'first' ? names.slice(0, 1) : names.filter((n) => wanted.includes(n.toLowerCase()));
      opts.sheets = list;
    }
    return new SourceBook(name, XLSX.read(buffer, opts));
  }

  /** Test helper: build a workbook from named array-of-arrays sheets. */
  static fromAoas(name: string, sheets: Record<string, unknown[][]>): SourceBook {
    const wb = XLSX.utils.book_new();
    for (const [n, aoa] of Object.entries(sheets)) XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(aoa as never[][]), n);
    return new SourceBook(name, wb);
  }

  /**
   * A copy of this workbook in which one header cell of `sheet` reads `to` instead of `from` (rows 1..`maxRow`, trimmed,
   * case-insensitive match). The original workbook is not changed (parsed workbooks are reused between runs).
   * Returns null when the sheet or the header is not there.
   */
  withHeaderAlias(sheet: string, from: string, to: string, maxRow = 5): SourceBook | null {
    const name = this.wb.SheetNames.find((s) => s.toLowerCase() === sheet.toLowerCase());
    const ws = name ? this.wb.Sheets[name] : undefined;
    if (!name || !ws || !ws['!ref']) return null;
    const norm = (s: string) => s.replace(/[\r\n]+/g, '').trim().toLowerCase();
    const range = XLSX.utils.decode_range(ws['!ref']);
    for (let r = range.s.r; r <= Math.min(range.e.r, maxRow - 1); r++) {
      for (let c = range.s.c; c <= range.e.c; c++) {
        const addr = XLSX.utils.encode_cell({ r, c });
        const cell = ws[addr] as XLSX.CellObject | undefined;
        if (!cell || cell.v === undefined || cell.v === null || norm(String(cell.v)) !== norm(from)) continue;
        const sheetCopy: XLSX.WorkSheet = { ...ws, [addr]: { t: 's', v: to, w: to } };
        const copy = new SourceBook(this.name, { ...this.wb, Sheets: { ...this.wb.Sheets, [name]: sheetCopy } });
        copy.role = this.role;
        return copy;
      }
    }
    return null;
  }

  get sheetNames(): string[] {
    return this.wb.SheetNames;
  }

  /** VBA `Sheets(1)` */
  firstSheet(): SheetGrid | null {
    return this.sheetAt(0);
  }

  sheetAt(index: number): SheetGrid | null {
    const n = this.wb.SheetNames[index];
    return n && this.wb.Sheets[n] ? this.grid(n) : null;
  }

  /** VBA `Sheets("name")` (Excel sheet names are case-insensitive). */
  sheet(name: string): SheetGrid | null {
    const n = this.wb.SheetNames.find((s) => s.toLowerCase() === name.toLowerCase());
    return n && this.wb.Sheets[n] ? this.grid(n) : null;
  }

  private grid(name: string): SheetGrid {
    let g = this.cache.get(name);
    if (!g) {
      g = new SheetGrid(this.wb.Sheets[name]);
      this.cache.set(name, g);
    }
    return g;
  }
}
