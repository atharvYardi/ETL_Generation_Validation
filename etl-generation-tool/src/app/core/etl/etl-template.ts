import { CellValue, EtlTable } from '../models/etl.models';
import { ETL_TEMPLATES, EtlTemplateDef } from './etl-templates.generated';
import { parseVbaDateString } from './excel-dates';
import { assignLikeExcel } from './vba-helpers';

export function getTemplate(sheet: string): EtlTemplateDef {
  const t = ETL_TEMPLATES.find((x) => x.sheet.toLowerCase() === sheet.toLowerCase());
  if (!t) throw new Error(`Unknown ETL template: ${sheet}`);
  return t;
}

/**
 * Writes data rows into an ETL sheet laid out exactly like the workbook template (title row 1,
 * headers row 2, data from row 3). Column lookup mirrors `Application.Match(name, Rows(2), 0)`:
 * exact, case-insensitive, first occurrence.
 */
export class EtlSheetBuilder {
  readonly template: EtlTemplateDef;
  readonly rows: CellValue[][] = [];
  private current: CellValue[] | null = null;
  private readonly index = new Map<string, number>();

  /** `template`: a variant of the sheet layout (RealPage number formats); default = the workbook template of `sheet`. */
  constructor(sheet: string, template?: EtlTemplateDef) {
    this.template = template ?? getTemplate(sheet);
    this.template.headers.forEach((h, i) => {
      const k = h.toLowerCase();
      if (h !== '' && !this.index.has(k)) this.index.set(k, i);
    });
  }

  /** Column index (0-based) or -1. */
  col(header: string): number {
    return this.index.get(header.toLowerCase()) ?? -1;
  }

  /** Worksheet row number the next appended row will occupy (data starts at row 3). */
  get nextSheetRow(): number {
    return this.rows.length + 3;
  }

  /** Property code of each row, only filled when `startRow(owner)` is used. */
  readonly owners: string[] = [];

  startRow(owner?: string): void {
    this.current = new Array<CellValue>(this.template.headers.length).fill(null);
    this.rows.push(this.current);
    this.owners.push(owner ?? '');
  }

  /** `Cells(r, colMap(header)).Value = value` for a String RHS (Excel number coercion applies unless the column is Text). */
  setString(header: string, value: string, forceText = false): void {
    const i = this.col(header);
    if (i < 0 || !this.current) return;
    const fmt = this.template.formats[this.template.headers[i]];
    const text = fmt === '@' || forceText;
    // Excel also turns full m/d/yyyy strings into real dates in non-Text cells.
    if (!text && /^\d{1,2}\/\d{1,2}\/(\d{2}|\d{4})$/.test(value)) {
      const d = parseVbaDateString(value);
      if (d) {
        this.current[i] = d;
        return;
      }
    }
    this.current[i] = assignLikeExcel(value, fmt === '@', forceText);
  }

  /** `Cells(r, c).Value = someCell.Value`: Strings are coerced like typed input, numbers/dates/booleans are copied as they are. */
  setVariant(header: string, value: string | number | boolean | Date | null): void {
    if (typeof value === 'string') this.setString(header, value);
    else this.setRaw(header, value);
  }

  /** `Cells(r, colMap(header)).Value = <number or boolean literal>` */
  setRaw(header: string, value: CellValue): void {
    const i = this.col(header);
    if (i < 0 || !this.current) return;
    this.current[i] = value;
  }

  build(): EtlTable {
    const t: EtlTable = { sheet: this.template.sheet, title: this.template.title, headers: [...this.template.headers], rows: this.rows };
    if (this.owners.some((o) => o !== '')) t.owners = [...this.owners];
    if (this.template !== getTemplate(this.template.sheet)) t.formats = { ...this.template.formats };
    return t;
  }
}
