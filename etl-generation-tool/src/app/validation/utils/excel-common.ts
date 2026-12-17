import { WorksheetAdapter } from './worksheet-adapter';

/** VBA CleanTrim */
export function cleanTrim(txt: unknown): string {
  if (txt === null || txt === undefined) {
    return '';
  }
  let s = String(txt);
  s = s.replace(/\u00a0/g, '');
  s = s.replace(/[\r\n]/g, '');
  return s.trim();
}

/**
 * Match Excel column headers that wrap in the cell (e.g. Config "MI/Vac\\nDate" vs file "MI/Vac Date").
 */
export function normalizeHeaderLabel(txt: unknown): string {
  let s = String(txt ?? '');
  s = s.replace(/\u00a0/g, ' ');
  s = s.replace(/[\r\n]+/g, ' ');
  s = s.replace(/\s+/g, ' ').trim();
  return s;
}

function headerLabelsMatch(cell: unknown, headerName: string): boolean {
  const a = normalizeHeaderLabel(cell);
  const b = normalizeHeaderLabel(headerName);
  if (a === '' || b === '') {
    return false;
  }
  return strCompare(a, b);
}

/** VBA StrComp ... vbTextCompare */
export function strCompare(a: string, b: string): boolean {
  return a.localeCompare(b, undefined, { sensitivity: 'accent' }) === 0;
}

export function findHeaderRow(
  ws: WorksheetAdapter,
  headerName: string,
  headerRowStart = 1,
  headerRowEnd = 20,
): number {
  let maxLastCol = 1;
  for (let r = headerRowStart; r <= headerRowEnd; r++) {
    maxLastCol = Math.max(maxLastCol, ws.lastColInRow(r));
  }
  for (let r = headerRowStart; r <= headerRowEnd; r++) {
    for (let c = 1; c <= maxLastCol; c++) {
      if (headerLabelsMatch(ws.get(r, c), headerName)) {
        return r;
      }
    }
  }
  return 0;
}

export function findHeaderRowDynamic(
  ws: WorksheetAdapter,
  headerNames: string[],
  headerRowStart = 1,
  headerRowEnd = 20,
): number {
  for (const name of headerNames) {
    const rowNum = findHeaderRow(ws, name, headerRowStart, headerRowEnd);
    if (rowNum !== 0) {
      return rowNum;
    }
  }
  return 0;
}

export function findHeaderColumn(
  ws: WorksheetAdapter,
  headerName: string,
  headerRowStart = 1,
  headerRowEnd = 20,
): number {
  let maxLastCol = 1;
  for (let r = headerRowStart; r <= headerRowEnd; r++) {
    maxLastCol = Math.max(maxLastCol, ws.lastColInRow(r));
  }
  for (let r = headerRowStart; r <= headerRowEnd; r++) {
    for (let c = 1; c <= maxLastCol; c++) {
      if (headerLabelsMatch(ws.get(r, c), headerName)) {
        return c;
      }
    }
  }
  return 0;
}

export function findHeaderColumnDynamic(
  ws: WorksheetAdapter,
  headerNames: string[],
  headerRowStart = 1,
  headerRowEnd = 20,
): number {
  for (const name of headerNames) {
    const colNum = findHeaderColumn(ws, name, headerRowStart, headerRowEnd);
    if (colNum !== 0) {
      return colNum;
    }
  }
  return 0;
}

export function colLetterToIndex(col: string): number {
  let n = 0;
  const u = col.toUpperCase();
  for (let i = 0; i < u.length; i++) {
    n = n * 26 + (u.charCodeAt(i) - 64);
  }
  return n;
}

export function colIndexToLetter(col: number): string {
  let n = col;
  let s = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

/** Parses A1 or AA8 style references (single cell). */
export function parseA1(ref: string): { row: number; col: number } {
  const m = /^([A-Za-z]+)(\d+)$/.exec(ref.trim());
  if (!m) {
    throw new Error(`Invalid A1 reference: ${ref}`);
  }
  return { col: colLetterToIndex(m[1]), row: parseInt(m[2], 10) };
}

export function getNumericPart(val: unknown): number | null {
  if (val === null || val === undefined || val === '') {
    return null;
  }
  if (typeof val === 'number' && !Number.isNaN(val)) {
    return val;
  }
  const s = String(val);
  const m = s.match(/-?\d+(?:\.\d+)?/);
  return m ? Number(m[0]) : null;
}

/** Property_Filter / Building_Filter header scan (rows 1–50, all used columns). */
export function findHeaderRowWide(
  ws: WorksheetAdapter,
  headerText: string,
  headerRowStart = 1,
  headerRowEnd = 50,
): number {
  const maxLastCol = ws.maxUsedColumn();
  for (let r = headerRowStart; r <= headerRowEnd; r++) {
    for (let c = 1; c <= maxLastCol; c++) {
      if (headerLabelsMatch(ws.get(r, c), headerText)) {
        return r;
      }
    }
  }
  return 0;
}

export function findHeaderColumnInRow(
  ws: WorksheetAdapter,
  hdrRow: number,
  headerText: string,
): number {
  const maxLastCol = ws.maxUsedColumn();
  for (let c = 1; c <= maxLastCol; c++) {
    if (headerLabelsMatch(ws.get(hdrRow, c), headerText)) {
      return c;
    }
  }
  return 0;
}

/** Normalize dates for validation compare (mm/dd/yy strings vs Date cells). Returns YYYY-MM-DD or null. */
export function normalizeComparableDate(value: unknown): string | null {
  if (value instanceof Date && !Number.isNaN(value.getTime())) {
    const y = value.getFullYear();
    const m = String(value.getMonth() + 1).padStart(2, '0');
    const d = String(value.getDate()).padStart(2, '0');
    return `${y}-${m}-${d}`;
  }
  const s = cleanTrim(String(value ?? ''));
  if (s === '') {
    return null;
  }
  const m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})$/);
  if (!m) {
    return null;
  }
  let year = parseInt(m[3]!, 10);
  if (year < 100) {
    year += year < 50 ? 2000 : 1900;
  }
  const month = String(parseInt(m[1]!, 10)).padStart(2, '0');
  const day = String(parseInt(m[2]!, 10)).padStart(2, '0');
  return `${year}-${month}-${day}`;
}

export function countNonEmptyInColumn(
  ws: WorksheetAdapter,
  col: number,
  startRow: number,
  endRow?: number,
): number {
  const last = endRow ?? ws.lastUsedRowInCol(col);
  let count = 0;
  for (let r = startRow; r <= last; r++) {
    if (cleanTrim(ws.get(r, col) ?? '') !== '') {
      count++;
    }
  }
  return count;
}

export function countNonEmptyInColumnFromValues(ws: WorksheetAdapter, col: number): number {
  const last = ws.lastUsedRowInCol(col);
  if (last < 7) {
    return 0;
  }
  return countNonEmptyInColumn(ws, col, 7, last);
}

/** Excel TRIM: collapse internal whitespace and trim edges. */
export function worksheetTrim(txt: unknown): string {
  if (txt === null || txt === undefined) {
    return '';
  }
  return String(txt).replace(/\s+/g, ' ').trim();
}

/** VBA Val(): numeric prefix of a string. */
export function vbaVal(val: unknown): number {
  if (val === null || val === undefined || val === '') {
    return 0;
  }
  if (typeof val === 'number' && !Number.isNaN(val)) {
    return val;
  }
  const m = String(val).trim().match(/^-?\d+(?:\.\d+)?/);
  return m ? Number(m[0]) : 0;
}

/**
 * Number the way VBA CDbl reads it: accepts a currency symbol ("$1,257.00"),
 * thousands commas and accounting negatives "(12.50)". Returns NaN when not numeric.
 */
export function vbaToNumber(txt: string): number {
  let s = txt.trim();
  if (s === '') {
    return Number.NaN;
  }
  let negative = false;
  if (/^\(.*\)$/.test(s)) {
    negative = true;
    s = s.slice(1, -1).trim();
  }
  s = s.replace(/^([-+]?)\s*[$£€¥]\s*/, '$1').replace(/,/g, '');
  const n = Number(s);
  if (!Number.isFinite(n) || s === '') {
    return Number.NaN;
  }
  return negative ? -n : n;
}

/** VBA IsNumeric on a string (currency symbols and thousands commas allowed, like VBA). */
export function vbaIsNumeric(txt: string): boolean {
  if (txt === '') {
    return false;
  }
  return !Number.isNaN(vbaToNumber(txt));
}

/** VBA Like with * and ? wildcards (case-insensitive). */
export function vbaLike(pattern: string, text: string): boolean {
  const escaped = pattern
    .replace(/[.+^${}()|[\]\\]/g, '\\$&')
    .replace(/\*/g, '.*')
    .replace(/\?/g, '.');
  return new RegExp(`^${escaped}$`, 'i').test(text);
}

export const EXCEL_GREEN_RGB = 'rgb(198, 239, 206)';
export const EXCEL_RED_RGB = 'rgb(255, 199, 206)';
