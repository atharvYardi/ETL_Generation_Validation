import { CellValue, ErrorEntry, EtlModuleResult } from '../../models/etl.models';
import { EtlSheetBuilder } from '../etl-template';
import { parseVbaDateString, utcDate } from '../excel-dates';
import { resolveReportProperty } from '../modules/report-property';
import { BuildContext } from '../property-lookup';
import { SheetGrid } from '../sheet-grid';
import { SourceBook } from '../source-book';
import { vbaTrim } from '../vba-helpers';
import { REALPAGE_MAPPING_SETS } from './realpage-mapping';
import { realPageTemplate } from './realpage-templates';
import { dataRowCountAfterHeader, pickBestWorksheet, sheetNameScore } from '../workbook-sheet-picker';
import { CellScalar, MappingPair, containsText, excelTrim, numericValue, parseVbaNumber, stripToAlphanumeric, trimmedValue, unitWithoutBuilding } from './realpage-utils';

/**
 * RealPage SecurityDeposit.bas: PullSecurityDepositData (Deposit on Hand report -> ETL_FinDeposits).
 *
 * One output row per resident and per deposit column (Security / Pet / Other) whose amount is above 0. The columns come from the
 * "Security deposit columns" mapping (Security Deposit!P4:Q17); the three Charge Codes (J11:J13), the Post Month (C13) and the
 * Property Code (C11) are settings.
 */

const SHEET = 'ETL_FinDeposits';
const SEARCH_TERMS = [
  'Resident HouseHold Name',
  'Resident Household Name',
  'Resident Name',
  'Unit Number',
  'Deposit End Balance',
  'Resident Balance on Hand',
  'Ending Balance',
  'Required Unit Deposit',
  'Required Pet Deposit',
  'Required Other Deposit',
];

/** Deposit on Hand vs Resident Deposit Audit (Totals by Resident) use different amount column titles. */
const SECURITY_DEPOSIT_ALIASES = ['Deposit End Balance', 'Resident Balance on Hand', 'Ending Balance', 'Required Unit Deposit'];
const PET_DEPOSIT_ALIASES = ['Required Pet Deposit', 'Pet Deposit End Balance', 'Pet Deposit'];
const OTHER_DEPOSIT_ALIASES = ['Required Other Deposit', 'Other Deposit End Balance', 'Other Deposit'];
const RESIDENT_ALIASES = ['Resident HouseHold Name', 'Resident Household Name', 'Resident Name', 'Name'];
const UNIT_ALIASES = ['Unit Number', 'Bldg/Unit', 'Unit', 'Unit Code'];

function resolveDepositColumn(dict: Map<string, number>, mapped: string, aliases: string[]): number {
  const names = mapped !== '' ? [mapped, ...aliases.filter((a) => a.toLowerCase() !== mapped.toLowerCase())] : aliases;
  for (const name of names) {
    const col = depositColumnIndex(dict, name);
    if (col > 0) return col;
  }
  return 0;
}

const DEPOSIT_SHEET_HINTS = {
  bonus: [/totals by resident/, /deposit on hand/, /deposits on hand/],
  penalty: [/^index$/i, /summary of gl/, /totals by gl/, /multi-property balance/],
};

/** Scans every tab; picks the sheet with resident + unit + deposit amount columns and the most data. */
export function bestDepositDataSheet(book: SourceBook): { grid: SheetGrid; headerRow: number; sheetName: string } | null {
  const picked = pickBestWorksheet(book, (g, sheetName) => {
    const headerRow = findDepositHeaderRow(g);
    if (headerRow === 0) return null;
    const dict = mapDepositHeaders(g, headerRow);
    const residentCol = resolveDepositColumn(dict, '', RESIDENT_ALIASES);
    const unitCol = resolveDepositColumn(dict, '', UNIT_ALIASES);
    const depositCol = resolveDepositColumn(dict, '', SECURITY_DEPOSIT_ALIASES);
    const colsFound = (residentCol > 0 ? 1 : 0) + (unitCol > 0 ? 1 : 0) + (depositCol > 0 ? 1 : 0);
    if (colsFound < 2) return null;
    let score = colsFound * 25;
    score += sheetNameScore(sheetName, DEPOSIT_SHEET_HINTS);
    const keyCol = unitCol > 0 ? unitCol : residentCol;
    const dataRows = dataRowCountAfterHeader(g, headerRow, keyCol);
    score += Math.min(20, Math.floor(dataRows / 3));
    return { score, dataRows, detail: { headerRow } };
  });
  if (!picked) return null;
  return { grid: picked.grid, headerRow: picked.detail.headerRow, sheetName: picked.sheetName };
}
const HEADER_ROWS_SPAN = 5;
const MAX_HEADER_SEARCH = 50;

// ------------------------------------------------------------------ header detection

/** Text of one source column over the next five rows: line breaks as spaces, joined by one space, doubled spaces collapsed. */
function combinedHeader(g: SheetGrid, headerRow: number, col: number): string {
  let combined = '';
  for (let off = 0; off < HEADER_ROWS_SPAN; off++) {
    const v = trimmedValue(g, headerRow + off, col).replace(/\n/g, ' ').replace(/\r/g, ' ');
    if (v !== '') combined = combined !== '' ? `${combined} ${v}` : v;
  }
  return vbaTrim(combined).replace(/ {2,}/g, ' ');
}

/** `Cells(r, Columns.Count).End(xlToLeft).Column`: 1 for an empty row. */
const lastColumnOf = (g: SheetGrid, r: number): number => Math.max(1, g.lastColInRow(r));

/** FindHeaderRow: the first row (1..50) where at least two columns contain one of the search terms. */
export function findDepositHeaderRow(g: SheetGrid): number {
  const maxRow = Math.min(g.lastRowInColumn(1), MAX_HEADER_SEARCH);
  for (let i = 1; i <= maxRow; i++) {
    let found = 0;
    const lastCol = lastColumnOf(g, i);
    for (let j = 1; j <= lastCol; j++) {
      const combined = combinedHeader(g, i, j);
      if (combined !== '' && SEARCH_TERMS.some((t) => containsText(combined, t))) found++;
    }
    if (found >= 2) return i;
  }
  return 0;
}

/** MapSourceHeaders: Scripting.Dictionary (binary compare, insertion ordered, later columns overwrite): original / upper-case / Excel-trimmed text -> column. */
export function mapDepositHeaders(g: SheetGrid, headerRow: number): Map<string, number> {
  const dict = new Map<string, number>();
  const lastCol = lastColumnOf(g, headerRow);
  for (let j = 1; j <= lastCol; j++) {
    const combined = combinedHeader(g, headerRow, j);
    if (combined === '') continue;
    dict.set(combined, j);
    dict.set(combined.toUpperCase(), j);
    dict.set(excelTrim(combined), j);
  }
  return dict;
}

/** GetColumnIndex: exact (upper-case), then per key: same text, same text without spaces, all words of the name in the key, all words of the key in the name. */
export function depositColumnIndex(dict: Map<string, number>, headerName: string): number {
  const search = vbaTrim(headerName).replace(/ {2,}/g, ' ').toUpperCase();
  const exact = dict.get(search);
  if (exact !== undefined) return exact;

  const searchNoSpaces = search.replace(/ /g, '');
  const searchWords = search === '' ? [] : search.split(' '); // VBA Split("") has UBound -1
  for (const [key, col] of dict) {
    const nk = vbaTrim(key).replace(/ {2,}/g, ' ').toUpperCase();
    if (nk === search) return col;
    if (nk.replace(/ /g, '') === searchNoSpaces) return col;
    if (searchWords.length > 0 && searchWords.every((w) => w === '' || containsText(nk, w))) return col;
    const keyWords = nk === '' ? [] : nk.split(' ');
    if (keyWords.length > 0 && keyWords.every((w) => w === '' || containsText(search, w))) return col;
  }
  return 0;
}

/** GetSourceColumnFromMapping: the source of the first row whose target matches (upper-case compare), "" when there is none. */
export function sourceColumnFromMapping(rows: MappingPair[], target: string): string {
  const hit = rows.find((r) => vbaTrim(r.target).toUpperCase() === target.toUpperCase());
  return hit ? vbaTrim(hit.source) : '';
}

/** GetColumnIndexFromMapping: the column of the first row with this target AND a source name. */
function columnFromMapping(dict: Map<string, number>, rows: MappingPair[], target: string): number {
  for (const r of rows) {
    if (vbaTrim(r.target).toUpperCase() === target.toUpperCase()) {
      const src = vbaTrim(r.source);
      if (src !== '') return depositColumnIndex(dict, src);
    }
  }
  return 0;
}

// ------------------------------------------------------------------ values

/** BuildTenantCode (before StripToAlphanumeric): unit + last name + first name [+ the rest of the first names when longer than one letter]. */
export function buildTenantCode(unit: string, resident: string): string {
  const comma = resident.indexOf(',');
  if (comma >= 0) {
    const lastPart = vbaTrim(resident.slice(0, comma));
    const firstPart = vbaTrim(resident.slice(comma + 1));
    if (firstPart === '') return unit + lastPart;
    const words = firstPart.split(' ');
    const firstWord = vbaTrim(words[0]);
    let code = unit + lastPart + firstWord;
    if (words.length > 1) {
      const rest = vbaTrim(firstPart.slice(firstWord.length));
      if (rest.length > 1) code += rest;
    }
    return code;
  }
  const parts = resident.split(' ');
  let last = '';
  for (let i = 1; i < parts.length; i++) {
    if (last !== '') last += ' ';
    last += parts[i];
  }
  return unit + last + parts[0].replace(/ /g, '');
}

/** GetNumericValue: IsNumeric -> CDbl, else the text without "$" and ","  and "(" as "-" and ")" removed, else 0. */
export function depositAmountOf(v: CellScalar): number {
  const n = numericValue(v);
  if (n !== null) return n;
  const cleaned = vbaTrim(String(v)).replace(/\$/g, '').replace(/,/g, '').replace(/\(/g, '-').replace(/\)/g, '');
  return parseVbaNumber(cleaned) ?? 0;
}

/** FormatPostMonth + Excel's parsing of the "mm/yyyy" text it writes: the first day of that month as a date; anything else stays text. */
export function postMonthValue(raw: string): Date | string {
  const s = vbaTrim(raw);
  const asDate = parseVbaDateString(s);
  if (asDate) return utcDate(asDate.getUTCFullYear(), asDate.getUTCMonth() + 1, 1);
  const my = /^(\d{1,2})\/(\d{4})$/.exec(s) ?? /^(\d{4})-(\d{1,2})$/.exec(s);
  if (my) {
    const [y, m] = my[0].includes('/') ? [+my[2], +my[1]] : [+my[1], +my[2]];
    if (m >= 1 && m <= 12) return utcDate(y, m, 1);
  }
  const parts = s.split('/');
  return s.includes('/') && parts.length === 2 && /^\d+$/.test(vbaTrim(parts[0])) ? `${String(+parts[0]).padStart(2, '0')}/${parts[1]}` : s;
}

/** FormatInvoiceDate: blank stays blank, a date-looking text becomes a date, anything else is kept as it is. */
export function invoiceDateValue(v: CellScalar): Date | string | null {
  if (v === null) return null;
  const s = vbaTrim(typeof v === 'string' ? v : v instanceof Date ? `${v.getUTCMonth() + 1}/${v.getUTCDate()}/${v.getUTCFullYear()}` : String(v));
  if (s === '') return null;
  if (v instanceof Date) return v;
  return parseVbaDateString(s) ?? s;
}

// ------------------------------------------------------------------ module

function mappingRows(ctx?: BuildContext): MappingPair[] {
  return ctx?.options?.mappings?.['security-deposit'] ?? REALPAGE_MAPPING_SETS.find((s) => s.id === 'security-deposit')!.defaults;
}

export function buildFinDepositsRealPage(books: SourceBook[], ctx?: BuildContext): EtlModuleResult {
  const out = new EtlSheetBuilder(SHEET, realPageTemplate(SHEET));
  const log: string[] = [];
  const issues: ErrorEntry[] = [];
  const result = (): EtlModuleResult => ({ tables: [out.build()], issues, log });
  const fail = (message: string, file = '') => {
    issues.push({ sheet: SHEET, column: 'Property_Code', row: 0, message, ...(file ? { file } : {}) });
    log.push(file ? `${file}: skipped (${message})` : message);
  };

  const postMonthText = vbaTrim(ctx?.options?.values?.['postMonth'] ?? '');
  if (postMonthText === '') {
    fail('Missing Post Month.');
    return result();
  }
  const postMonth = postMonthValue(postMonthText);
  const v = ctx?.options?.values ?? {};
  const chargeCodes = [vbaTrim(v['securityChargeCode'] ?? 'sdunit'), vbaTrim(v['petChargeCode'] ?? ''), vbaTrim(v['otherChargeCode'] ?? '')];
  const rows = mappingRows(ctx);

  const reports = books.filter((b) => b.role === 'deposit');
  if (reports.length === 0) log.push('No Deposit on Hand report provided.');

  for (const book of reports) {
    const prop = resolveReportProperty(book.name, ctx, reports.length, SHEET, log, issues);
    if (prop === null) continue;
    const located = bestDepositDataSheet(book);
    const g = located?.grid ?? null;
    const headerRow = located?.headerRow ?? 0;
    if (!g || headerRow === 0) {
      fail('Could not find column headers in source file. For Resident Deposit Audit exports, the tool uses the Totals by Resident sheet (Unit Number and Resident Balance on Hand).', book.name);
      continue;
    }
    if (book.sheetNames.length > 1 && located) {
      log.push(`${book.name}: using worksheet "${located.sheetName}" (scanned ${book.sheetNames.length} tabs).`);
    }
    const dict = mapDepositHeaders(g, headerRow);

    const residentMapped = sourceColumnFromMapping(rows, 'Resident Name');
    const unitMapped = sourceColumnFromMapping(rows, 'Unit Code');
    const depositSources = [sourceColumnFromMapping(rows, 'Security Deposit Amount'), sourceColumnFromMapping(rows, 'Pet Deposit Amount'), sourceColumnFromMapping(rows, 'Other Deposit Amount')];
    const depositAliasLists = [SECURITY_DEPOSIT_ALIASES, PET_DEPOSIT_ALIASES, OTHER_DEPOSIT_ALIASES];
    const residentCol = resolveDepositColumn(dict, residentMapped, RESIDENT_ALIASES);
    const unitCol = resolveDepositColumn(dict, unitMapped, UNIT_ALIASES);
    const residentSource = residentMapped || RESIDENT_ALIASES[0];
    const unitSource = unitMapped || UNIT_ALIASES[0];
    if (depositSources.every((s) => s === '')) {
      fail('Deposit column names are empty in the mapping. Check the mapping for Security Deposit Amount, Pet Deposit Amount and Other Deposit Amount.', book.name);
      continue;
    }
    const depositCols = depositSources.map((s, i) => resolveDepositColumn(dict, s, depositAliasLists[i]));
    if (depositCols.every((c) => c === 0)) {
      const labels = ['Security', 'Pet', 'Other'];
      fail(
        `Could not find any deposit amount columns in source file. Mapped names: ${depositSources.map((s, i) => `${labels[i]}=${s || '(blank)'}`).join('; ')}. For Resident Deposit Audit reports use Resident Balance on Hand (or map Security Deposit Amount to that column); Deposit on Hand reports use Deposit End Balance.`,
        book.name,
      );
      continue;
    }
    if (residentCol === 0) {
      fail(`Could not find column: ${residentSource} in source file.`, book.name);
      continue;
    }
    if (unitCol === 0) {
      fail(`Could not find column: ${unitSource} in source file.`, book.name);
      continue;
    }

    const depositNumberCol = columnFromMapping(dict, rows, 'DepositNumber');
    const fromDateCol = columnFromMapping(dict, rows, 'FromDate');
    const toDateCol = columnFromMapping(dict, rows, 'ToDate');
    const invoiceDateCol = columnFromMapping(dict, rows, 'Invoice_Date');
    const notesCol = columnFromMapping(dict, rows, 'Notes');
    const companyCol = columnFromMapping(dict, rows, 'Company');
    const fundingCol = columnFromMapping(dict, rows, 'FundingEntity');

    const lastRow = Math.max(g.lastRowInColumn(lastColumnOf(g, headerRow)), g.lastRowInColumn(residentCol));
    if (lastRow <= headerRow) {
      log.push(`${book.name}: no data found in source file.`);
      continue;
    }

    const raw = (r: number, c: number): CellScalar => (g.isError(r, c) ? null : g.value(r, c));
    const put = (header: string, value: Date | string | null): void => {
      if (value instanceof Date) out.setRaw(header, value);
      else if (typeof value === 'string') out.setString(header, value);
    };

    let count = 0;
    for (let r = headerRow + 1; r <= lastRow; r++) {
      const resident = trimmedValue(g, r, residentCol);
      const unit = unitWithoutBuilding(trimmedValue(g, r, unitCol));
      if (resident === '') continue;

      for (let i = 0; i < 3; i++) {
        if (depositCols[i] === 0) continue;
        const amount = depositAmountOf(raw(r, depositCols[i]));
        if (!(amount > 0)) continue;

        out.startRow(prop);
        out.setString('Tenant_Code', stripToAlphanumeric(buildTenantCode(unit, resident)));
        out.setString('Charge_Code', chargeCodes[i]);
        if (depositNumberCol > 0) out.setVariant('DepositNumber', raw(r, depositNumberCol));
        out.setRaw('Amount', amount);
        out.setString('Property_Code', prop);
        if (fromDateCol > 0) put('FromDate', invoiceDateValue(raw(r, fromDateCol)));
        if (toDateCol > 0) put('ToDate', invoiceDateValue(raw(r, toDateCol)));
        put('Post_Month', postMonth);
        if (invoiceDateCol > 0) put('Invoice_Date', invoiceDateValue(raw(r, invoiceDateCol)));
        out.setString('IsReverse_JE', '1');
        if (notesCol > 0) out.setVariant('Notes', raw(r, notesCol) as CellValue);
        else out.setString('Notes', 'Beginning Balance Deposit');
        if (companyCol > 0) out.setVariant('Company', raw(r, companyCol));
        if (fundingCol > 0) out.setVariant('FundingEntity', raw(r, fundingCol));
        count++;
      }
    }
    log.push(`${book.name}: ${count} deposit row(s) for ${prop}.`);
  }
  return result();
}
