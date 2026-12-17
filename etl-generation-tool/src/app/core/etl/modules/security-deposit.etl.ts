import { CoaLite, ErrorEntry, EtlModuleResult } from '../../models/etl.models';
import { utcDate, parseVbaDateString } from '../excel-dates';
import { EtlSheetBuilder } from '../etl-template';
import { BuildContext, propertyFromFileName } from '../property-lookup';
import { SheetGrid } from '../sheet-grid';
import { SourceBook } from '../source-book';
import { cleanTrim, cstr, textEquals, vbaTrim } from '../vba-helpers';

/**
 * SecurityDeposit.Generate_ETL_FinDeposits_Sheet (+ SelectSDFilePathC8_K8 and GetChargeCodes, which build the deposit-type
 * table the generator reads): Deposit on Hand report -> ETL_FinDeposits.
 *
 * In the workbook the user fills C8 (report), C11 (Property Code), C13 (Go Live Date) and the deposit-type table (O9:R19):
 *   - type list = every distinct "Deposit Type" value of the report, Include = "Yes";
 *   - Charge Code = COA Mapping lookup, first by "Source Charge Code Name", then by "Voyager Charge Code Name".
 * Here the type list is built the same way, Include is "Yes" unless the type is named in the "Deposit types to leave out"
 * setting, and the COA Mapping page supplies the codes.
 *
 * Tool deviations (reported in the run log / Error Tracking):
 *   - the macro stops with a message when an included type has no charge code; the tool skips that type and keeps the others;
 *   - the Property Code comes from the file name / Property Matrix per file (several properties in one run); the Property Code
 *     setting is used only when exactly one report is loaded and its name does not tell.
 */

const TENANT_HEADERS = ['Name', 'Tenant', 'Tenant Name', 'Resident', 'Resident Name', 'Person Name'];
const UNIT_HEADERS = ['Unit', 'Unit Code', 'Unit Number', 'Apt Nbr', 'Apt', 'Apartment'];
const SHEET = 'ETL_FinDeposits';

// ---- FindHeaderRowSD / FindHeaderColumnSD: the row search removes line breaks, the column search turns them into spaces.
function maxLastCol(g: SheetGrid, rowStart: number, rowEnd: number): number {
  let max = 1;
  for (let r = rowStart; r <= rowEnd; r++) max = Math.max(max, g.lastColInRow(r));
  return max;
}

function headerRowSD(g: SheetGrid, name: string, rowStart = 1, rowEnd = 20): number {
  const maxCol = maxLastCol(g, rowStart, rowEnd);
  for (let r = rowStart; r <= rowEnd; r++) {
    for (let c = 1; c <= maxCol; c++) {
      if (g.isError(r, c)) continue;
      if (textEquals(cleanTrim(cstr(g.value(r, c)).replace(/\r/g, '').replace(/\n/g, '')), name)) return r;
    }
  }
  return 0;
}

function headerColSD(g: SheetGrid, name: string, rowStart = 1, rowEnd = 20): number {
  const maxCol = maxLastCol(g, rowStart, rowEnd);
  for (let r = rowStart; r <= rowEnd; r++) {
    for (let c = 1; c <= maxCol; c++) {
      if (g.isError(r, c)) continue;
      if (textEquals(cleanTrim(cstr(g.value(r, c)).replace(/\r/g, ' ').replace(/\n/g, ' ')), name)) return c;
    }
  }
  return 0;
}

const firstOf = <T>(names: string[], find: (n: string) => T, none: T): T => {
  for (const n of names) {
    const v = find(n);
    if (v !== none) return v;
  }
  return none;
};

/** CleanUnitCodeSD */
export function cleanUnitCodeSD(raw: string): string {
  let u = raw.replace(/\s+/g, '-');
  u = u.replace(/[^A-Za-z0-9-]/g, '');
  u = u.replace(/-+/g, '-');
  while (u.startsWith('-')) u = u.slice(1);
  while (u.endsWith('-')) u = u.slice(0, -1);
  return u;
}

/** Tenant key of the macro: unit & last name & first name (a trailing one-letter / "X." middle initial is dropped). */
export function tenantKey(unitCode: string, tenantName: string): string {
  const comma = tenantName.indexOf(',');
  let last: string;
  let first: string;
  if (comma >= 0) {
    last = vbaTrim(tenantName.slice(0, comma));
    first = vbaTrim(tenantName.slice(comma + 1));
  } else {
    last = tenantName;
    first = '';
  }
  const parts = first.split(' ');
  if (parts.length > 1) {
    const lastPart = parts[parts.length - 1];
    if (lastPart.length === 1 || /^[A-Za-z]\.$/.test(lastPart)) first = vbaTrim(parts.slice(0, -1).join(' '));
  }
  return unitCode + last + first;
}

/** GetChargeCodes: COA Mapping lookup by source name, then by Voyager name (whole cell, case-insensitive). */
export function chargeCodeFor(depositName: string, coa: CoaLite[]): string | null {
  const key = depositName.toLowerCase();
  const bySource = coa.find((r) => r.source.trim().toLowerCase() === key && r.source.trim() !== '');
  if (bySource) return vbaTrim(bySource.voyager);
  const byName = coa.find((r) => r.description.trim().toLowerCase() === key && r.description.trim() !== '');
  return byName ? vbaTrim(byName.voyager) : null;
}

/** Go Live Date setting: yyyy-mm-dd (date field) or a US date typed in. */
export function parseGoLive(raw: string | undefined): Date | null {
  const s = (raw ?? '').trim();
  const iso = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s);
  if (iso) {
    const d = utcDate(+iso[1], +iso[2], +iso[3]);
    return d.getUTCMonth() === +iso[2] - 1 ? d : null;
  }
  return s === '' ? null : parseVbaDateString(s);
}

/** SelectSDFilePathC8_K8: distinct "Deposit Type" values, in order of appearance (the dictionary is case-sensitive). */
export function depositTypesOf(g: SheetGrid): string[] | null {
  const headerRow = headerRowSD(g, 'Deposit Type');
  const headerCol = headerColSD(g, 'Deposit Type');
  if (headerRow === 0 || headerCol === 0) return null;
  const last = g.lastRowInColumn(headerCol);
  const seen = new Set<string>();
  const out: string[] = [];
  for (let r = headerRow + 1; r <= last; r++) {
    if (g.isError(r, headerCol)) continue;
    const v = cleanTrim(cstr(g.value(r, headerCol)));
    if (v === '') continue;
    if (textEquals(v, 'Deposit Type') || v.replace(/^ +/, '').slice(0, 11).toLowerCase() === '# deposits:') continue;
    if (!seen.has(v)) {
      seen.add(v);
      out.push(v);
    }
  }
  return out;
}

export function buildFinDeposits(books: SourceBook[], ctx?: BuildContext): EtlModuleResult {
  const out = new EtlSheetBuilder(SHEET);
  const log: string[] = [];
  const issues: ErrorEntry[] = [];
  const issue = (column: string, message: string, file?: string) => issues.push({ sheet: SHEET, column, row: 0, message, file });
  const values = ctx?.options?.values ?? {};
  const coa = ctx?.options?.coa ?? [];

  const goLive = parseGoLive(values['goLiveDate']);
  if (!goLive) {
    issue('Post_Month', 'Go Live Date is missing or not a valid date. Enter it before generating (the Post Month is the first day of the month before it).');
    return { tables: [out.build()], issues, log };
  }
  const month = goLive.getUTCMonth(); // 0-based month of Go Live; month before = month - 1
  const postMonth = month === 0 ? utcDate(goLive.getUTCFullYear() - 1, 12, 1) : utcDate(goLive.getUTCFullYear(), month, 1);

  const excluded = new Set(
    (values['excludedTypes'] ?? '')
      .split(/[,;\n]/)
      .map((s) => cleanTrim(s).toLowerCase())
      .filter((s) => s !== ''),
  );
  const manualCode = vbaTrim(values['propertyCode'] ?? '');
  if (manualCode !== '' && books.length > 1) log.push('The Property Code setting is ignored because several deposit reports are loaded; each report\'s property is taken from its file name or the Property Matrix.');

  for (const book of books) {
    const g = book.firstSheet();
    if (!g) {
      log.push(`${book.name}: skipped (no sheet).`);
      continue;
    }

    // ---- Property Code (C11)
    let propertyCode = '';
    const fromName = propertyFromFileName(book.name, ctx?.lookup ?? null);
    if (books.length === 1 && manualCode !== '') propertyCode = manualCode;
    else if (fromName) {
      propertyCode = fromName.code;
      log.push(`${book.name}: Property Code ${propertyCode} taken from ${fromName.how}.`);
    }
    if (propertyCode === '') {
      const m = `Property Code missing for ${book.name}: it is not in the file name${ctx?.lookup ? '' : ' (and no Property Matrix was uploaded to look it up)'}. ${books.length === 1 ? 'Enter it in the Property Code setting.' : 'Rename the file to start with the property code (e.g. "b09 ... depositsonhand.xls").'}`;
      issue('Property_Code', m, book.name);
      log.push(`${book.name}: skipped (Property Code missing).`);
      continue;
    }

    // ---- columns
    const headerRow = firstOf(TENANT_HEADERS, (n) => headerRowSD(g, n), 0);
    if (headerRow === 0) {
      issue('Tenant_Code', `Cannot locate the header row in ${book.name} (no "Name", "Tenant", "Resident" or "Person Name" header in rows 1-20).`, book.name);
      log.push(`${book.name}: skipped (header row not found).`);
      continue;
    }
    const colTenant = firstOf(TENANT_HEADERS, (n) => headerColSD(g, n), 0);
    const colUnit = firstOf(UNIT_HEADERS, (n) => headerColSD(g, n), 0);
    const colDepType = headerColSD(g, 'Deposit Type', headerRow);
    const colBal = headerColSD(g, 'Balance On Hand', headerRow);
    const colInDate = headerColSD(g, 'Indate', headerRow);
    if (colTenant * colUnit * colDepType * colBal * colInDate === 0) {
      const missing = [['Tenant', colTenant], ['Unit', colUnit], ['Deposit Type', colDepType], ['Balance On Hand', colBal], ['Indate', colInDate]]
        .filter(([, c]) => c === 0)
        .map(([n]) => n)
        .join(', ');
      issue('Tenant_Code', `Missing required column(s) in ${book.name}: ${missing}.`, book.name);
      log.push(`${book.name}: skipped (missing columns: ${missing}).`);
      continue;
    }

    // ---- deposit-type table (O9:R19)
    const types = depositTypesOf(g) ?? [];
    const table = types.map((name) => ({
      name,
      include: !excluded.has(name.toLowerCase()),
      code: chargeCodeFor(name, coa) ?? '',
    }));
    let blocked = false;
    for (const t of table) {
      if (!t.include) log.push(`${book.name}: deposit type "${t.name}" left out.`);
      else if (t.code === '') {
        blocked = true;
        issue('Charge_Code', `Deposit Type "${t.name}" in ${book.name} is included but has no Charge Code: add it to the COA Mapping page (Source Charge Code "${t.name}" with its Voyager Charge Code), or list it under "Deposit types to leave out". Its rows were skipped.`, book.name);
      } else log.push(`${book.name}: deposit type "${t.name}" -> charge code ${t.code}.`);
    }

    // ---- rows
    let added = 0;
    const last = g.lastRowInColumn(colTenant);
    for (let i = headerRow + 1; i <= last; i++) {
      const cellText = (c: number) => (g.isError(i, c) ? '' : vbaTrim(cstr(g.value(i, c))));
      const tenantName = cellText(colTenant);
      const unitCode = cleanUnitCodeSD(cellText(colUnit));
      const depType = cellText(colDepType);
      const amt = g.isError(i, colBal) ? null : g.value(i, colBal);
      const invDate = g.isError(i, colInDate) ? null : g.value(i, colInDate);
      if (tenantName === '' || unitCode === '' || depType === '' || amt === null || amt === '' || amt === 0) continue;

      const entry = table.find((t) => textEquals(t.name, depType));
      if (!entry || !entry.include || entry.code === '') continue;

      out.startRow(propertyCode);
      out.setString('Tenant_Code', tenantKey(unitCode, tenantName));
      out.setString('Charge_Code', entry.code);
      out.setVariant('Amount', amt);
      out.setString('Property_Code', propertyCode);
      out.setRaw('Post_Month', postMonth);
      out.setVariant('Invoice_Date', invDate);
      out.setRaw('IsReverse_JE', 1);
      out.setString('Notes', 'Beginning Balance Deposit');
      added++;
    }
    log.push(`${book.name}: ${added} deposit row(s) for ${propertyCode}${blocked ? ' (some types skipped: no charge code)' : ''}.`);
  }
  return { tables: [out.build()], issues, log };
}
