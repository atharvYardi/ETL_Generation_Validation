// xlsx-js-style = SheetJS 0.18.5 with cell styles on write (plain "xlsx" cannot write a fill colour). Reading stays on "xlsx".
import * as XLSX from 'xlsx-js-style';
import { CellValue, ErrorEntry, EtlTable } from '../models/etl.models';
import { getTemplate } from '../etl/etl-template';
import { ETL_MANDATORY, MANDATORY_FILL_RGB } from '../etl/etl-mandatory.generated';
import { cleanNumber, dateToSerial, parseVbaDateString } from '../etl/excel-dates';
import { DEFAULT_ETL_SOURCE, EtlSource } from '../etl/sources/etl-source';
export interface SheetSpec {
  name: string;
  aoa: CellValue[][];
  /** Optional column widths (characters). */
  widths?: number[];
  /** Excel number format per column index for Date cells (default m/d/yyyy). */
  dateFormats?: string[];
  /** ETL sheets: the header row (0-based index in `aoa`) and which of its columns are mandatory (filled like the macro workbook). */
  header?: { row: number; mandatory: boolean[] };
}

export interface EtlSheetOptions {
  /** ETL Source whose macro workbook decides which columns are mandatory (default MRI BostonPost). */
  source?: EtlSource;
  /** Add one empty row at the end, directly after the last data row. Row numbers and column layout are unchanged. */
  blankRow?: boolean;
}

/** Mandatory header cells of an ETL sheet in the macro workbook of `source` (exact header text). */
export function mandatoryHeaders(source: EtlSource, sheet: string): Set<string> {
  const book = ETL_MANDATORY[source] ?? ETL_MANDATORY[DEFAULT_ETL_SOURCE] ?? {};
  const key = Object.keys(book).find((k) => k.toLowerCase() === sheet.toLowerCase());
  return new Set(key ? book[key] : []);
}

/** Columns that hold dates: the template gives them a date format, or the header says so (Move_In_Date, Lease_From_Date, Post_Month ...). */
const DATE_HEADER = /date|move_?in|move_?out|post_?month|credit_?year/i;

/** Date cells always show as 6/12/2008 (slashes, no leading zeros), whatever the regional settings of the PC are. */
export const DATE_FORMAT = 'm/d/yyyy';

/** ETL sheet layout of the workbook: row 1 = title, row 2 = headers, rows 3.. = data. */
export function etlTableToSheet(t: EtlTable, name = t.sheet, opts: EtlSheetOptions = {}): SheetSpec {
  let formats: Record<string, string> = {};
  let isTemplate = true;
  try {
    formats = t.formats ?? getTemplate(t.sheet).formats;
  } catch {
    isTemplate = false; /* not an ETL template sheet */
  }
  // date columns: every value that reads as a date is written as a real Excel date, also in columns the template keeps as Text
  const isDate = t.headers.map((h) => isTemplate && h.trim() !== '' && (DATE_HEADER.test(h) || /[dy]/.test(formats[h] ?? '') && formats[h] !== '@'));
  const rows = isTemplate
    ? t.rows.map((row) =>
        row.map((v, c) => {
          if (!isDate[c] || typeof v !== 'string') return v;
          const d = parseVbaDateString(v);
          return d ?? v;
        }),
      )
    : t.rows;
  const dateFormats = isTemplate ? t.headers.map(() => DATE_FORMAT) : undefined;
  const spec: SheetSpec = { name, aoa: [[t.title], t.headers, ...rows], dateFormats };
  if (isTemplate) {
    // mandatory columns are highlighted like the macro workbook does in row 2
    const must = mandatoryHeaders(opts.source ?? DEFAULT_ETL_SOURCE, t.sheet);
    spec.header = { row: 1, mandatory: t.headers.map((h) => must.has(h)) };
  }
  if (opts.blankRow) {
    // one empty row after the last data row, ready for typing; title, headers and data keep their rows
    spec.aoa = [[t.title], t.headers, ...rows, t.headers.map(() => null)];
  }
  return spec;
}

/** Excel sheet names: max 31 chars, no []:*?/\ */
export function safeSheetName(n: string): string {
  return n.replace(/[\[\]:*?/\\]/g, '_').slice(0, 31) || 'Sheet1';
}

export function writeWorkbook(sheets: SheetSpec[]): ArrayBuffer {
  const wb = XLSX.utils.book_new();
  for (const s of sheets) {
    // Dates become real Excel serials with a date number format (no time-zone conversion).
    const dateCells: [number, number][] = [];
    const aoa = s.aoa.map((row, r) =>
      row.map((v, c) => {
        if (v instanceof Date) {
          dateCells.push([r, c]);
          return dateToSerial(v);
        }
        return typeof v === 'number' ? cleanNumber(v) : v; // no 3427.7000000000003 in the file
      }),
    );
    const ws = XLSX.utils.aoa_to_sheet(aoa as never[][]);
    for (const [r, c] of dateCells) {
      const cell = ws[XLSX.utils.encode_cell({ r, c })];
      if (cell) cell.z = s.dateFormats?.[c] ?? DATE_FORMAT;
    }
    if (s.header) {
      s.header.mandatory.forEach((must, c) => {
        const cell = must ? ws[XLSX.utils.encode_cell({ r: s.header!.row, c })] : undefined;
        if (cell) cell.s = { fill: { patternType: 'solid', fgColor: { rgb: MANDATORY_FILL_RGB } } };
      });
    }
    if (s.widths) ws['!cols'] = s.widths.map((wch) => ({ wch }));
    XLSX.utils.book_append_sheet(wb, ws, safeSheetName(s.name));
  }
  return XLSX.write(wb, { bookType: 'xlsx', type: 'array', compression: true }) as ArrayBuffer;
}

/** Error_Tracking layout of the workbook (Sheet, Column, Row, Error Logs). */
export function errorSheet(errors: ErrorEntry[]): SheetSpec {
  return {
    name: 'Error_Tracking',
    widths: [26, 28, 8, 70, 40],
    aoa: [
      ['Sheet', 'Column', 'Row', 'Error Logs', 'Source File'],
      ...errors.map((e) => [e.sheet, e.column, e.row === 0 ? '' : e.row, e.message, e.file ?? ''] as CellValue[]),
    ],
  };
}
