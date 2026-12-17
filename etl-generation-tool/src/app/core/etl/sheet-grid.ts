import * as XLSX from 'xlsx';
import { cleanNumber, serialToDate } from './excel-dates';

/**
 * Read-only, 1-based view of a worksheet that mimics the Excel object-model calls the macros use
 * (Cells(r,c).Value / .Text, End(xlUp), End(xlToLeft), MergeArea).
 */
export class SheetGrid {
  private readonly lastRowUsed: number;
  private readonly lastColUsed: number;
  private readonly mergeTopLeft = new Map<string, [number, number]>();

  constructor(private readonly ws: XLSX.WorkSheet) {
    const ref = ws['!ref'];
    if (ref) {
      const range = XLSX.utils.decode_range(ref);
      this.lastRowUsed = range.e.r + 1;
      this.lastColUsed = range.e.c + 1;
    } else {
      this.lastRowUsed = 0;
      this.lastColUsed = 0;
    }
    for (const m of ws['!merges'] ?? []) {
      for (let r = m.s.r; r <= m.e.r; r++) {
        for (let c = m.s.c; c <= m.e.c; c++) {
          this.mergeTopLeft.set(`${r + 1},${c + 1}`, [m.s.r + 1, m.s.c + 1]);
        }
      }
    }
  }

  /** Build a grid from an array-of-arrays (tests, in-memory sheets). */
  static fromAoa(aoa: unknown[][], merges: XLSX.Range[] = []): SheetGrid {
    const ws = XLSX.utils.aoa_to_sheet(aoa as never[][]);
    if (merges.length) ws['!merges'] = merges;
    return new SheetGrid(ws);
  }

  /** First worksheet of a workbook buffer (VBA `Sheets(1)`) or a named one. */
  static fromWorkbook(wb: XLSX.WorkBook, sheet: number | string = 0): SheetGrid | null {
    const name = typeof sheet === 'number' ? wb.SheetNames[sheet] : wb.SheetNames.find((n) => n.toLowerCase() === sheet.toLowerCase());
    if (!name) return null;
    return new SheetGrid(wb.Sheets[name]);
  }

  get maxRow(): number {
    return this.lastRowUsed;
  }

  get maxCol(): number {
    return this.lastColUsed;
  }

  private cell(r: number, c: number): XLSX.CellObject | undefined {
    if (r < 1 || c < 1) return undefined;
    return this.ws[XLSX.utils.encode_cell({ r: r - 1, c: c - 1 })] as XLSX.CellObject | undefined;
  }

  /** Range.Value. `null` when the cell is empty. Error cells return an `{ error }` marker. */
  value(r: number, c: number): string | number | boolean | Date | null {
    const cell = this.cell(r, c);
    if (!cell || cell.v === undefined || cell.v === null) return null;
    if (cell.t === 'e') return null;
    // Date-formatted numbers are VT_DATE in VBA. Converted from the serial here (SheetJS Date objects are time-zone shifted).
    if (cell.t === 'n' && cell.z && typeof cell.v === 'number' && XLSX.SSF.is_date(String(cell.z))) return serialToDate(cell.v);
    if (typeof cell.v === 'number') return cleanNumber(cell.v); // 3427.7000000000003 in the file is 3427.7, as Excel shows it
    return cell.v as string | number | boolean | Date;
  }

  /** Range.Text (formatted text as displayed). */
  text(r: number, c: number): string {
    const cell = this.cell(r, c);
    if (!cell || cell.v === undefined || cell.v === null) return '';
    if (cell.w !== undefined) return cell.w;
    return typeof cell.v === 'number' ? String(cleanNumber(cell.v)) : String(cell.v);
  }

  /** Cell holds an Excel error (#N/A, #REF! ...). VBA string functions raise "Type mismatch" on these. */
  isError(r: number, c: number): boolean {
    return this.cell(r, c)?.t === 'e';
  }

  isEmpty(r: number, c: number): boolean {
    const v = this.value(r, c);
    return v === null || v === '';
  }

  /** Range.MergeCells ? MergeArea.Cells(1,1) : the cell itself. */
  mergeAnchor(r: number, c: number): [number, number] {
    return this.mergeTopLeft.get(`${r},${c}`) ?? [r, c];
  }

  /** `Cells(Rows.Count, col).End(xlUp).Row` (0 when the column is empty). */
  lastRowInColumn(c: number): number {
    for (let r = this.lastRowUsed; r >= 1; r--) {
      if (!this.isEmpty(r, c)) return r;
    }
    return 0;
  }

  /** `Cells(r, Columns.Count).End(xlToLeft).Column` (0 when the row is empty). */
  lastColInRow(r: number): number {
    for (let c = this.lastColUsed; c >= 1; c--) {
      if (!this.isEmpty(r, c)) return c;
    }
    return 0;
  }
}
