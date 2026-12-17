import { SheetGrid } from './sheet-grid';

/**
 * Ports of the macro helpers in Common.bas plus the VBA built-ins they rely on.
 * Names mirror the VBA names so the macro source can be compared side by side.
 */

/** VBA `Trim`: strips only ordinary spaces (Chr(32)), unlike JS `trim()`. */
export function vbaTrim(s: string): string {
  let start = 0;
  let end = s.length;
  while (start < end && s.charCodeAt(start) === 32) start++;
  while (end > start && s.charCodeAt(end - 1) === 32) end--;
  return s.slice(start, end);
}

/** VBA implicit conversion of a cell value to String (`CStr`, `Trim(cell.Value)`). */
export function cstr(v: string | number | boolean | Date | null | undefined): string {
  if (v === null || v === undefined) return '';
  if (typeof v === 'string') return v;
  if (typeof v === 'boolean') return v ? 'True' : 'False';
  if (v instanceof Date) {
    // VBA CStr(Date): "m/d/yyyy" or "m/d/yyyy h:mm:ss AM/PM" (US locale)
    const d = `${v.getUTCMonth() + 1}/${v.getUTCDate()}/${v.getUTCFullYear()}`;
    const hasTime = v.getUTCHours() || v.getUTCMinutes() || v.getUTCSeconds();
    if (!hasTime) return d;
    const h = v.getUTCHours();
    const h12 = h % 12 === 0 ? 12 : h % 12;
    const pad = (n: number) => String(n).padStart(2, '0');
    return `${d} ${h12}:${pad(v.getUTCMinutes())}:${pad(v.getUTCSeconds())} ${h < 12 ? 'AM' : 'PM'}`;
  }
  return String(v);
}

/** Common.CleanTrim: remove Chr(160), Chr(10), Chr(13), then Trim. */
export function cleanTrim(txt: string): string {
  return vbaTrim(txt.replace(/\u00A0/g, '').replace(/\n/g, '').replace(/\r/g, ''));
}

/** Common.AlphanumericOnly: keep A-Z, a-z, 0-9. */
export function alphanumericOnly(s: string): string {
  return s.replace(/[^A-Za-z0-9]/g, '');
}

/** `StrComp(a, b, vbTextCompare) = 0` */
export function textEquals(a: string, b: string): boolean {
  return a.toLowerCase() === b.toLowerCase();
}

function headerCellText(grid: SheetGrid, r: number, c: number): string {
  const v = cstr(grid.value(r, c));
  return cleanTrim(v.replace(/\r/g, '').replace(/\n/g, ''));
}

function maxLastColumn(grid: SheetGrid, rowStart: number, rowEnd: number): number {
  let max = 1;
  for (let r = rowStart; r <= rowEnd; r++) {
    const lc = grid.lastColInRow(r);
    if (lc > max) max = lc;
  }
  return max;
}

/** Common.FindHeaderRow(ws, name, rowStart=1, rowEnd=20) */
export function findHeaderRow(grid: SheetGrid, headerName: string, rowStart = 1, rowEnd = 20): number {
  const maxCol = maxLastColumn(grid, rowStart, rowEnd);
  for (let r = rowStart; r <= rowEnd; r++) {
    for (let c = 1; c <= maxCol; c++) {
      if (textEquals(headerCellText(grid, r, c), headerName)) return r;
    }
  }
  return 0;
}

/** Common.FindHeaderColumn(ws, name, rowStart=1, rowEnd=20): row-major scan, case-insensitive exact match. */
export function findHeaderColumn(grid: SheetGrid, headerName: string, rowStart = 1, rowEnd = 20): number {
  const maxCol = maxLastColumn(grid, rowStart, rowEnd);
  for (let r = rowStart; r <= rowEnd; r++) {
    for (let c = 1; c <= maxCol; c++) {
      if (textEquals(headerCellText(grid, r, c), headerName)) return c;
    }
  }
  return 0;
}

/** Common.FindHeaderColumnDynamic: first header name (in the given order) that is found. */
export function findHeaderColumnDynamic(grid: SheetGrid, names: string[], rowStart = 1, rowEnd = 20): number {
  for (const n of names) {
    const c = findHeaderColumn(grid, n, rowStart, rowEnd);
    if (c !== 0) return c;
  }
  return 0;
}

/** Common.FindHeaderRowDynamic */
export function findHeaderRowDynamic(grid: SheetGrid, names: string[], rowStart = 1, rowEnd = 20): number {
  for (const n of names) {
    const r = findHeaderRow(grid, n, rowStart, rowEnd);
    if (r !== 0) return r;
  }
  return 0;
}

/**
 * Property.FindHeaderColumnSmartExact: normalise (remove spaces and "/", upper-case) and match the
 * header text alone or combined with the cell directly below it (two-line headers); merged cells
 * use the merge-area anchor text.
 */
export function findHeaderColumnSmartExact(grid: SheetGrid, headerName: string, rowStart = 1, rowEnd = 20): number {
  const norm = (s: string) => s.replace(/ /g, '').replace(/\//g, '').toUpperCase();
  const clean = (s: string) => vbaTrim(s.replace(/\r/g, '').replace(/\n/g, ''));
  const target = norm(headerName);
  for (let r = rowStart; r <= rowEnd; r++) {
    const lastCol = grid.lastColInRow(r);
    for (let c = 1; c <= lastCol; c++) {
      const [ar, ac] = grid.mergeAnchor(r, c);
      const textVal = clean(grid.text(ar, ac));
      const nextVal = clean(grid.text(r + 1, c));
      const combined = norm(textVal + nextVal);
      if (norm(textVal) === target || combined === target) return c;
    }
  }
  return 0;
}

/**
 * Property.FindHeaderRowSmart: `Cells.Find(What, LookIn:=xlValues, LookAt:=xlWhole, MatchCase:=False)`
 * scanning row by row, left to right. Whole-cell, case-insensitive; no trimming.
 */
export function findHeaderRowSmart(grid: SheetGrid, headerText: string): number {
  const target = headerText.toLowerCase();
  for (let r = 1; r <= grid.maxRow; r++) {
    for (let c = 1; c <= grid.maxCol; c++) {
      if (grid.isEmpty(r, c)) continue;
      if (grid.text(r, c).toLowerCase() === target) return r;
    }
  }
  return 0;
}

/** VBA `IsNumeric(String)` for the plain forms that occur in sheets (sign, digits, decimal point, exponent, thousand separators). */
export function vbaIsNumeric(s: string): boolean {
  const t = vbaTrim(s);
  return /^[+-]?((\d{1,3}(,\d{3})+|\d+)(\.\d*)?|\.\d+)([eEdD][+-]?\d+)?$/.test(t);
}

/** VBA `Val(String)`: the leading number of the text, 0 when there is none (no thousand separators, no currency). */
export function vbaVal(s: string): number {
  const m = /^\s*([+-]?(\d+\.?\d*|\.\d+)([eEdD][+-]?\d+)?)/.exec(s);
  return m ? Number(m[1].replace(/[dD]/, 'e')) : 0;
}

/** VBA `CLng(Double)`: rounds half to even. */
export function vbaCLng(n: number): number {
  const f = Math.floor(n);
  const d = n - f;
  if (d < 0.5) return f;
  if (d > 0.5) return f + 1;
  return f % 2 === 0 ? f : f + 1;
}

/** `Format(n, "0.00")` as the text VBA writes. */
export function vbaFormat2(n: number): string {
  const sign = n < 0 ? -1 : 1;
  return ((sign * Math.round(Math.abs(n) * 100 + 1e-9)) / 100).toFixed(2);
}

/** Header text as the Unit Type macros read it: Chr(10) -> space, Chr(13) removed, trimmed, lower-case. */
export function headerLower(raw: string): string {
  return vbaTrim(raw.replace(/\n/g, ' ').replace(/\r/g, '')).toLowerCase();
}

/**
 * What Excel does when VBA assigns a String to `Range.Value` in a General-format cell: a string that
 * looks like a plain number is stored as a number. Text-format ('@') columns keep the string.
 * Leading-apostrophe text (`"'" & x`) is represented by passing `forceText = true`.
 */
export function assignLikeExcel(value: string, textFormat: boolean, forceText = false): string | number | null {
  if (value === '') return null;
  if (forceText || textFormat) return value;
  // Excel ignores spaces around a number it parses from text ("1 " becomes 1).
  const t = value.replace(/^ +| +$/g, '');
  // A leading zero ("007", "02134", "0123456789") is kept: the value stays text instead of becoming 7 / 2134 / 123456789.
  if (/^[+-]?0\d/.test(t)) return value;
  if (/^[+-]?(\d+(\.\d*)?|\.\d+)([eE][+-]?\d+)?$/.test(t)) {
    const n = Number(t);
    if (Number.isFinite(n)) return n;
  }
  return value;
}
