import { SheetGrid } from '../sheet-grid';
import { dateToSerial, utcDate } from '../excel-dates';
import { cstr, vbaTrim } from '../vba-helpers';

/**
 * Parsing / text helpers of the RealPage ETL generators. They mirror the VBA built-ins and the Common.bas helpers of
 * "Aff Implementation Tool_RealPage.xlsm" (see docs/04-realpage-etl.md). Nothing here is shared with the MRI BostonPost code.
 */

export type CellScalar = string | number | boolean | Date | null;

/** One row of a mapping table as the builders read it (source column -> target). */
export interface MappingPair {
  source: string;
  target: string;
}

/** `Application.WorksheetFunction.Trim`: outer spaces off, runs of spaces collapsed to one. */
export function excelTrim(s: string): string {
  return s.replace(/ {2,}/g, ' ').replace(/^ +| +$/g, '');
}

/** Roommate.CleanString / header text clean-up: Chr(160), CR, LF and Tab become spaces, then Excel Trim. */
export function cleanString(s: string): string {
  return excelTrim(s.replace(/[\u00A0\r\n\t]/g, ' '));
}

/** Common.StripToAlphanumeric: `Trim`, then only A-Z, a-z and 0-9 are kept. */
export function stripToAlphanumeric(s: string): string {
  return vbaTrim(s).replace(/[^0-9A-Za-z]/g, '');
}

/**
 * TOOL ADDITION (not in the macro). RealPage rent rolls give "<building> <unit>" in one column (e.g. "1-00 FUL1A"); the building
 * number is not part of the Voyager Unit Code ("FUL1A", as in the Compliance Workbook). A leading building token made of
 * letters/digits with a hyphen ("1-00", "B-2") followed by a space is dropped; anything else is returned as it is.
 * Every RealPage ETL that builds a unit code or a tenant key from a rent roll uses this, so the keys stay equal across ETLs.
 */
export function unitWithoutBuilding(unit: string): string {
  const m = /^([A-Za-z0-9]+-[A-Za-z0-9]+)\s+(\S.*)$/.exec(vbaTrim(unit));
  return m ? m[2] : unit;
}

/** `InStr(1, text, part, vbTextCompare) > 0` */
export function containsText(text: string, part: string): boolean {
  return text.toLowerCase().includes(part.toLowerCase());
}

/** `StrComp(a, b, vbTextCompare) = 0` */
export function sameText(a: string, b: string): boolean {
  return a.toLowerCase() === b.toLowerCase();
}

/**
 * `IsNumeric(String)` + `CDbl(String)` for the forms report cells contain: sign (leading or trailing), `$`, thousands commas,
 * parentheses for a negative number and an exponent. Null when VBA's IsNumeric would be False.
 */
export function parseVbaNumber(raw: string): number | null {
  let t = vbaTrim(raw);
  if (t === '') return null;
  let negative = false;
  const paren = /^\((.*)\)$/.exec(t);
  if (paren) {
    negative = true;
    t = vbaTrim(paren[1]);
  }
  if (t.endsWith('-')) {
    negative = !negative;
    t = vbaTrim(t.slice(0, -1));
  }
  let sign = '';
  if (t.startsWith('+') || t.startsWith('-')) {
    sign = t[0];
    t = vbaTrim(t.slice(1));
  }
  if (t.startsWith('$')) t = vbaTrim(t.slice(1));
  if (!/^(\d[\d,]*(\.\d*)?|\.\d+)([eEdD][+-]?\d+)?$/.test(t)) return null;
  const n = Number(t.replace(/,/g, '').replace(/[dD]/, 'e'));
  if (!Number.isFinite(n)) return null;
  return (sign === '-') !== negative ? -n : n;
}

/** `CDbl(cell.Value2)` when `IsNumeric` is True, otherwise null. Empty cells are numeric 0 in VBA. */
export function numericValue(v: CellScalar): number | null {
  if (v === null) return 0;
  if (typeof v === 'number') return v;
  if (typeof v === 'boolean') return v ? -1 : 0;
  if (v instanceof Date) return dateToSerial(v);
  return parseVbaNumber(v);
}

/** `Cells(r, c).Value` as text (`CStr`); error cells (which make VBA stop with a type mismatch) read as blank. */
export function valueText(g: SheetGrid, r: number, c: number): string {
  if (r < 1 || c < 1 || g.isError(r, c)) return '';
  return cstr(g.value(r, c));
}

/** `Trim(Cells(r, c).Value)` */
export function trimmedValue(g: SheetGrid, r: number, c: number): string {
  return vbaTrim(valueText(g, r, c));
}

/** `Trim(Cells(r, c).Text)`: the text as Excel shows it. */
export function trimmedText(g: SheetGrid, r: number, c: number): string {
  if (r < 1 || c < 1) return '';
  return vbaTrim(g.text(r, c));
}

/** The date the macros call `Date` ("today"); the `today` option (yyyy-mm-dd) pins it for tests and repeatable runs. */
export function todayOf(values: Record<string, string> | undefined): Date {
  const iso = /^(\d{4})-(\d{2})-(\d{2})$/.exec(values?.['today'] ?? '');
  if (iso) return new Date(Date.UTC(+iso[1], +iso[2] - 1, +iso[3]));
  const n = new Date();
  return new Date(Date.UTC(n.getFullYear(), n.getMonth(), n.getDate()));
}

/** PhoneDigitsOnly: every character from "0" to "9". */
export function phoneDigitsOnly(s: string): string {
  return vbaTrim(s).replace(/[^0-9]/g, '');
}

/** FormatPhoneUS: digits only; 10 digits (or 11 starting with 1) as "(XXX) XXX-XXXX", any other count of digits unchanged, none = "". */
export function formatPhoneUS(raw: string): string {
  let digits = phoneDigitsOnly(raw);
  if (digits.length === 11 && digits.startsWith('1')) digits = digits.slice(1);
  if (digits.length === 10) return `(${digits.slice(0, 3)}) ${digits.slice(3, 6)}-${digits.slice(6)}`;
  return digits;
}

/** VBA `DateAdd("m", n, d)` / `DateAdd("yyyy", n / 12, d)`: the day is clamped to the length of the target month. */
export function addMonths(d: Date, months: number): Date {
  const total = d.getUTCFullYear() * 12 + d.getUTCMonth() + months;
  const y = Math.floor(total / 12);
  const m = total - y * 12;
  const dim = new Date(Date.UTC(y, m + 1, 0)).getUTCDate();
  return utcDate(y, m + 1, Math.min(d.getUTCDate(), dim));
}

/** `DateSerial(Year(d), Month(d) - 1, 1)`: the first day of the month before `d`. */
export function firstOfPreviousMonth(d: Date): Date {
  return new Date(Date.UTC(d.getUTCFullYear(), d.getUTCMonth() - 1, 1));
}

/** `d - 1` (the day before) */
export function dayBefore(d: Date): Date {
  return new Date(d.getTime() - 86_400_000);
}
