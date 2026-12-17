import { MAPPING_SETS } from '../../mapping/mapping.models';
import { CoaLite, ErrorEntry, EtlModuleResult } from '../../models/etl.models';
import { EtlSheetBuilder } from '../etl-template';
import { BuildContext } from '../property-lookup';
import { SheetGrid } from '../sheet-grid';
import { SourceBook } from '../source-book';
import { parseVbaNumber } from '../realpage/realpage-utils';
import { alphanumericOnly, cstr, vbaTrim } from '../vba-helpers';
import { resolveReportProperty } from './report-property';
import { parseGoLive } from './security-deposit.etl';

/**
 * ChgPrepay.PopulateETL_FinCharges + PopulateETL_FinPrePayments: A/R Aging report -> ETL_FinCharges and ETL_FinPrePayments.
 * The workbook's ChgPrepay sheet holds C8 (report), C12 (Property Code), C16 (Go Live Date), P9:P12 (the four source column names)
 * and P17 (optional PERSON prefix); the COA Mapping sheet decides, per Receivable Type, the Voyager charge code (OFFSET), whether
 * it is a subsidy charge and whether it is a suspense charge (Yes = prepayment to suspense, No = prepayment, blank = charge).
 * Here the four column names come from the "Charges & Prepayments columns" mapping set, the COA rows from the COA Mapping page and
 * the Property Code from the file name of each report (see report-property.ts).
 */

const CHARGES = 'ETL_FinCharges';
const PREPAY = 'ETL_FinPrePayments';
const MAX_HEADER_SEARCH_ROWS = 50;
const MAX_HEADER_ROWS_SPAN = 5;
const HEADER_COLS = 150;

// ------------------------------------------------------------------ text helpers

/** Replace line breaks, tabs and Chr(160) with a space, collapse double spaces, Trim. */
function flatten(v: string): string {
  return vbaTrim(v.replace(/[\r\n\t\u00A0]/g, ' ').replace(/ {2,}/g, ' '));
}

/** NormalizeChargeKey */
export const normalizeChargeKey = (s: string): string => flatten(s);

/** NormHeader: letters and digits only, upper-case (after collapsing spaces). */
export const normHeader = (s: string): string => s.replace(/[^A-Za-z0-9]/g, '').toUpperCase();

const eq = (a: string, b: string): boolean => a.toLowerCase() === b.toLowerCase();
const has = (s: string, part: string): boolean => s.toLowerCase().includes(part.toLowerCase());

/** GetCellOrMergeValue: CStr(Value) of the merge anchor, line breaks as spaces. */
function cellOrMerge(g: SheetGrid, r: number, c: number): string {
  const [ar, ac] = g.mergeAnchor(r, c);
  return flatten(g.isError(ar, ac) ? '' : cstr(g.value(ar, ac)));
}

/** GetOwnedColumnText: '' for a cell that belongs to a merge anchored in another column. */
function ownedText(g: SheetGrid, r: number, c: number): string {
  if (c <= 0) return '';
  if (g.mergeAnchor(r, c)[1] !== c) return '';
  let v = g.isError(r, c) ? '' : cstr(g.value(r, c));
  if (vbaTrim(v) === '') v = g.text(r, c);
  return flatten(v);
}

function ownedValue(g: SheetGrid, r: number, c: number): string | number | boolean | Date | null {
  if (c <= 0 || g.mergeAnchor(r, c)[1] !== c || g.isError(r, c)) return null;
  return g.value(r, c);
}

// ------------------------------------------------------------------ header detection (FindSourceHeaders)

interface SourceColumns {
  headerRow: number;
  unit: number;
  name: number;
  charge: number;
  balance: number;
}

/**
 * FindSourceHeaders: each of the four headers is looked for on its own (they can be on different rows, split over
 * several rows or over two neighbouring columns), scanning rows 1..50 and columns 1..150.
 */
export function findSourceHeaders(g: SheetGrid, mapUnit: string, mapName: string, mapCharge: string, mapAmount: string): SourceColumns | null {
  const nUnit = normHeader(mapUnit);
  const nName = normHeader(mapName);
  const nCharge = normHeader(mapCharge);
  const nAmount = normHeader(mapAmount);
  const cache = new Map<number, string>();
  const val = (r: number, c: number): string => {
    const k = r * 1024 + c;
    let v = cache.get(k);
    if (v === undefined) cache.set(k, (v = cellOrMerge(g, r, c)));
    return v;
  };
  const span = (r: number, c: number, n: number): string => {
    let s = '';
    for (let i = 0; i < n; i++) {
      const v = val(r + i, c);
      if (v.length > 0) s = `${s} ${v}`;
    }
    return vbaTrim(s);
  };

  let unit = 0;
  let name = 0;
  let charge = 0;
  let balance = 0;
  let rowUnit = 0;
  let rowName = 0;
  let rowCharge = 0;
  let rowBalance = 0;
  const test = (text: string, row: number, c: number): void => {
    const n = normHeader(text);
    if (n === '') return;
    if (n === nUnit && unit === 0) {
      unit = c;
      rowUnit = row;
    }
    if (n === nName && name === 0) {
      name = c;
      rowName = row;
    }
    if (n === nCharge && charge === 0) {
      charge = c;
      rowCharge = row;
    }
    if (n === nAmount && balance === 0) {
      balance = c;
      rowBalance = row;
    }
  };

  for (let sr = 1; sr <= MAX_HEADER_SEARCH_ROWS; sr++) {
    for (let c = 1; c <= HEADER_COLS; c++) {
      test(val(sr, c), sr, c);
      for (let rr = 1; rr <= MAX_HEADER_ROWS_SPAN - 1; rr++) if (sr + rr <= MAX_HEADER_SEARCH_ROWS) test(span(sr, c, rr + 1), sr + rr, c);
      for (let rr = 2; rr <= MAX_HEADER_ROWS_SPAN; rr++) if (sr + rr <= MAX_HEADER_SEARCH_ROWS) test(vbaTrim(`${val(sr, c)} ${val(sr + rr, c)}`), sr + rr, c);
      if (c < HEADER_COLS) {
        test(`${val(sr, c)} ${val(sr, c + 1)}`, sr, c);
        for (let rr = 1; rr <= 2; rr++) if (sr + rr <= MAX_HEADER_SEARCH_ROWS) test(`${span(sr, c, rr + 1)} ${span(sr, c + 1, rr + 1)}`, sr + rr, c);
      }
      if (unit > 0 && name > 0 && charge > 0 && balance > 0) {
        return { headerRow: Math.max(rowUnit, rowName, rowCharge, rowBalance), unit, name, charge, balance };
      }
    }
  }
  return null;
}

// ------------------------------------------------------------------ row filters

/** IsTotalRow: "Apt: 3 Total:" lines. */
function isTotalRow(g: SheetGrid, r: number, colName: number, colUnit: number): boolean {
  const raw = (c: number) => (g.isError(r, c) ? '' : vbaTrim(cstr(g.value(r, c))));
  const aptTotal = (v: string) => v.length > 0 && has(v, 'Total:') && has(v, 'Apt:');
  if (aptTotal(raw(4))) return true;
  for (let c = 1; c <= 8; c++) if (aptTotal(raw(c))) return true;
  const totalColon = (v: string) => has(v, 'Total') && v.includes(':');
  if (colName > 0 && totalColon(raw(colName))) return true;
  if (colUnit > 0 && totalColon(raw(colUnit))) return true;
  return false;
}

/** IsReportBannerRow: property title / page-break rows ("Oakland Station (0372) continued..."). */
function isBannerRow(unit: string, name: string): boolean {
  if (has(unit, 'continued') || has(name, 'continued')) return true;
  return vbaTrim(name) === '' && vbaTrim(unit) !== '' && !unit.includes(',') && unit.includes('(') && unit.includes(')');
}

function isNumericChargeKey(s: string): boolean {
  const t = vbaTrim(s);
  return t.length >= 5 && /^[0-9]+$/.test(t);
}

/** IsSourceHeaderRow: repeated header lines, footers and junk. */
function isSourceHeaderRow(unit: string, name: string, charge: string, amountVal: unknown, mapUnit: string, mapName: string, mapCharge: string, mapAmount: string): boolean {
  const amt = vbaTrim(cstr((amountVal ?? '') as never));
  if (eq(charge, mapCharge) || eq(name, mapName) || eq(unit, mapUnit) || eq(amt, mapAmount)) return true;
  const uu = unit.toUpperCase();
  if (uu === 'APT' || uu === 'NBR' || uu === 'LAST' || uu === 'PAYMENT') return true;
  if (vbaTrim(name).toUpperCase() === 'NAME' && (has(unit, 'Apt') || has(unit, 'Nbr'))) return true;
  if (has(unit, 'Name') && has(unit, 'Apt')) return true;
  if (has(unit, 'continued') || has(name, 'continued') || has(name, 'Receivable')) return true;
  if (has(charge, 'continued') || eq(charge, 'Total') || eq(charge, 'GL Account') || isNumericChargeKey(charge)) return true;
  if (eq(charge, 'Receivable') || eq(charge, 'Type') || (has(charge, 'Receivable') && has(charge, 'Type'))) return true;
  if (eq(charge, 'Current') || eq(charge, 'Over') || eq(charge, 'Amt') || eq(charge, 'Date') || eq(charge, 'Activ') || eq(charge, 'Evicti')) return true;
  if (eq(amt, 'Current') || eq(amt, 'Over')) return true;
  const nu = vbaTrim(name).toUpperCase();
  return nu === 'ACTIV' || nu === 'EVICTI';
}

/** StripBracketData: "Anderson, William (253631)" -> "Anderson, William". */
function stripBracketData(s0: string): string {
  const s = vbaTrim(s0);
  const open = s.indexOf('(');
  if (open >= 0) {
    const close = s.indexOf(')', open);
    if (close >= 0) {
      let out = vbaTrim(s.slice(0, open));
      if (close < s.length - 1) out += vbaTrim(s.slice(close + 1));
      return out;
    }
  }
  return s;
}

// ------------------------------------------------------------------ PERSON

const removeSpacesAndSpecial = (s: string): string => s.replace(/[^A-Za-z0-9]/g, '');

/** NormalizeFirstPart: letters and digits, single spaces between words. */
function normalizeFirstPart(s: string): string {
  let out = '';
  let lastSpace = true;
  for (const ch of s) {
    if (/[A-Za-z0-9]/.test(ch)) {
      out += ch;
      lastSpace = false;
    } else if (ch === ' ' && !lastSpace) {
      out += ' ';
      lastSpace = true;
    }
  }
  return vbaTrim(out);
}

/** ProcessPersonName: unit + last name (letters/digits) + first names. */
export function processPersonName(unit0: string, name0: string): string {
  const unit = vbaTrim(unit0);
  const name = vbaTrim(name0);
  if (name === '') return unit;
  const pos = name.indexOf(',');
  if (pos >= 0) return vbaTrim(unit + removeSpacesAndSpecial(vbaTrim(name.slice(0, pos))) + normalizeFirstPart(vbaTrim(name.slice(pos + 1))));
  return vbaTrim(unit + removeSpacesAndSpecial(name));
}

// ------------------------------------------------------------------ amount

/**
 * The macro's amount rule: `IsNumeric(v)` -> CDbl(v); a text amount goes through `IsStringAmount` / `ParseAmount` (commas and
 * brackets removed, an amount that has an opening bracket is negated): "(100)" -> -100, "(250.75)" -> -250.75, "1,234.50" -> 1234.5.
 * Anything else is 0.
 */
export function parseAmountValue(v: unknown): number {
  if (typeof v === 'number') return v;
  if (typeof v === 'boolean') return v ? -1 : 0;
  if (typeof v !== 'string') return 0;
  const raw = vbaTrim(v);
  if (raw === '') return 0;
  const n = parseVbaNumber(raw.replace(/[,()]/g, ''));
  if (n === null) return 0;
  return raw.includes('(') ? -n : n;
}

// ------------------------------------------------------------------ COA Mapping

interface CoaEntry {
  voyager: string;
  subsidy: boolean;
  suspense: string;
}

/** BuildCOALookupDict: Source Charge Code (case-insensitive) -> entry; the first row of a code wins. */
function buildCoa(rows: CoaLite[] | undefined): Map<string, CoaEntry> {
  const map = new Map<string, CoaEntry>();
  for (const r of rows ?? []) {
    const src = normalizeChargeKey(r.source);
    const k = src.toLowerCase();
    if (src === '' || map.has(k)) continue;
    const susp = normalizeChargeKey(r.suspense ?? '');
    map.set(k, { voyager: normalizeChargeKey(r.voyager), subsidy: normalizeChargeKey(r.subsidy ?? '').toUpperCase() === 'YES', suspense: susp.toUpperCase() === 'YES' ? 'Yes' : susp.toUpperCase() === 'NO' ? 'No' : susp });
  }
  return map;
}

// ------------------------------------------------------------------ module

function readColumns(ctx?: BuildContext): { unit: string; name: string; charge: string; amount: string } {
  const rows = ctx?.options?.mappings?.['chgprepay-columns'] ?? MAPPING_SETS.find((s) => s.id === 'chgprepay-columns')!.defaults;
  const by = (target: string, index: number) => vbaTrim((rows.find((r) => r.target.trim().toLowerCase() === target.toLowerCase()) ?? rows[index])?.source ?? '');
  return { unit: by('Unit Code', 0), name: by('Resident Name', 1), charge: by('Charge Code', 2), amount: by('Amount', 3) };
}

const addDays = (d: Date, n: number): Date => new Date(d.getTime() + n * 86_400_000);

export function buildChargesPrepay(books: SourceBook[], ctx?: BuildContext): EtlModuleResult {
  const charges = new EtlSheetBuilder(CHARGES);
  const prepay = new EtlSheetBuilder(PREPAY);
  const log: string[] = [];
  const issues: ErrorEntry[] = [];
  const result = (): EtlModuleResult => ({ tables: [charges.build(), prepay.build()], issues, log });
  const fail = (message: string, file = '') => {
    issues.push({ sheet: CHARGES, column: 'PROPERTY', row: 0, message, ...(file ? { file } : {}) });
    log.push(file ? `${file}: skipped (${message})` : message);
  };

  const goLive = parseGoLive(ctx?.options?.values?.['goLiveDate']);
  if (!goLive) {
    fail('Missing Go Live Date.');
    return result();
  }
  const dayBefore = addDays(goLive, -1);
  const postMonth = new Date(Date.UTC(goLive.getUTCFullYear(), goLive.getUTCMonth() - 1, 1)); // first day of the month before Go Live (also the HAP date)
  const personPrefix = vbaTrim(ctx?.options?.values?.['personPrefix'] ?? '');
  const cols = readColumns(ctx);
  if (cols.unit === '' || cols.name === '' || cols.charge === '' || cols.amount === '') {
    fail('The Charges & Prepayments columns mapping is incomplete (Unit Code, Resident Name, Charge Code and Amount need a source column).');
    return result();
  }
  const coa = buildCoa(ctx?.options?.coa);
  if (coa.size === 0) fail('The COA Mapping page is empty. Receivable Types cannot be mapped to Voyager charge codes (every OFFSET will be blank).');

  const agings = books.filter((b) => b.role === 'aging');
  if (agings.length === 0) log.push('No A/R Aging report provided.');

  for (const book of agings) {
    const prop = resolveReportProperty(book.name, ctx, agings.length, CHARGES, log, issues);
    if (prop === null) continue;

    // the first sheet that has all four headers
    let g: SheetGrid | null = null;
    let found: SourceColumns | null = null;
    for (let i = 0; i < book.sheetNames.length && !found; i++) {
      g = book.sheetAt(i);
      found = g ? findSourceHeaders(g, cols.unit, cols.name, cols.charge, cols.amount) : null;
    }
    if (!g || !found) {
      fail(`Could not find the required column headers (${cols.unit}, ${cols.name}, ${cols.charge}, ${cols.amount}) in the report. Check the column names on the Source-to-Voyager Mapping page.`, book.name);
      continue;
    }

    const last = Math.max(found.headerRow, g.lastRowInColumn(found.unit), g.lastRowInColumn(found.name), g.lastRowInColumn(found.charge), g.lastRowInColumn(found.balance));
    let lastUnit = '';
    let lastName = '';
    let chargeNo = 1;
    let prepayNo = 1;
    let chargeRows = 0;
    let prepayRows = 0;
    const unmapped = new Set<string>();

    for (let r = found.headerRow + 1; r <= last; r++) {
      if (isTotalRow(g, r, found.name, found.unit)) continue;

      let unit = flatten(ownedText(g, r, found.unit));
      let name = flatten(ownedText(g, r, found.name));
      const chargeKey = normalizeChargeKey(ownedText(g, r, found.charge));
      const amountVal = ownedValue(g, r, found.balance);
      name = stripBracketData(name);

      if (isBannerRow(unit, name)) continue;
      if (isSourceHeaderRow(unit, name, chargeKey, amountVal, cols.unit, cols.name, cols.charge, cols.amount)) continue;
      if (chargeKey === '') continue;

      // running tenant context: name-only rows (applicants) clear the unit, continuation rows (both blank) inherit it
      if (unit.length > 0) lastUnit = unit;
      if (name.length > 0) {
        lastName = name;
        if (unit.length === 0) lastUnit = '';
      }
      const contUnit = unit.length === 0 && name.length === 0 ? lastUnit : unit;
      const contName = unit.length === 0 && name.length === 0 ? lastName : name;
      unit = contUnit.length > 0 ? contUnit : unit;
      name = contName.length > 0 ? contName : name;

      const person = personPrefix + processPersonName(unit, name);
      const personKey = person.replace(/ /g, '').toUpperCase();
      if (personKey === 'APTNBRNAME' || personKey === 'APTNAME') continue;

      const entry = coa.get(chargeKey.toLowerCase());
      const amount = parseAmountValue(amountVal);

      // ---- ETL_FinCharges: not a suspense charge
      if (!(entry && entry.suspense.length > 0)) {
        const subsidy = !!entry?.subsidy;
        if (!entry) {
          unmapped.add(chargeKey);
          issues.push({ sheet: CHARGES, column: 'OFFSET', row: charges.nextSheetRow, file: book.name, message: `Receivable Type "${chargeKey}" is not listed in COA Mapping: OFFSET left blank.` });
        }
        charges.startRow(prop);
        charges.setRaw('TRANNUM', chargeNo++);
        charges.setString('PROPERTY', prop, true);
        charges.setString('PERSON', alphanumericOnly(person));
        charges.setString('OFFSET', entry?.voyager ?? '');
        charges.setRaw('AMOUNT', amount);
        charges.setRaw('DATE', subsidy ? postMonth : dayBefore);
        charges.setRaw('POSTMONTH', postMonth);
        charges.setString('NOTES', 'BEGINNING BALANCE');
        charges.setString('REF', subsidy ? ':HAP BEGINNING BALANCE' : 'BEGINNING BALANCE');
        chargeRows++;
      }

      // ---- ETL_FinPrePayments: charges the COA marks as suspense (Yes) or prepayment (No)
      if (entry && entry.suspense.length > 0) {
        const abs = Math.abs(amount);
        if (abs !== 0) {
          prepay.startRow(prop);
          prepay.setRaw('Id', prepayNo++);
          prepay.setString('Ext_Ref_Person_Id', alphanumericOnly(person));
          prepay.setRaw('Amount', abs);
          prepay.setString('Notes', entry.suspense === 'Yes' ? `:HAP - ${vbaTrim(entry.voyager)} - Prepayment to Suspense` : 'Prepay Beginning Balance');
          prepay.setString('Property_Code', prop, true);
          prepay.setRaw('Date', dayBefore);
          prepay.setRaw('POSTMONTH', postMonth);
          prepay.setString('CheckNumber', 'PREPAY');
          prepay.setString('IsAutoApply', '0');
          prepayRows++;
        }
      }
    }
    log.push(`${book.name}: ${chargeRows} charge(s) (${CHARGES}) and ${prepayRows} prepayment(s) (${PREPAY}) for ${prop}${unmapped.size > 0 ? `; not in COA Mapping: ${[...unmapped].join(', ')}` : ''}.`);
    // the macro only fills a sheet when it has rows: say why one of the two ETLs is empty
    if (chargeRows === 0 && prepayRows > 0) log.push(`${CHARGES} is empty: every Receivable Type of the report is marked Yes or No in "Is Suspense Charge Code" on the COA Mapping page, so all of it went to ${PREPAY}. Leave the column blank for a charge.`);
    if (prepayRows === 0 && chargeRows > 0) log.push(`${PREPAY} is empty: no Receivable Type of the report is marked Yes or No in "Is Suspense Charge Code" on the COA Mapping page (blank = charge, Yes / No = prepayment).`);
  }
  return result();
}
