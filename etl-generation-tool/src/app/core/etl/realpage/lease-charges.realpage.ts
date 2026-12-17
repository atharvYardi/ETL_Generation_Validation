import { ErrorEntry, EtlModuleResult } from '../../models/etl.models';
import { EtlSheetBuilder } from '../etl-template';
import { utcDate } from '../excel-dates';
import { resolveReportProperty } from '../modules/report-property';
import { parseGoLive } from '../modules/security-deposit.etl';
import { BuildContext } from '../property-lookup';
import { dataRowCountAfterHeader, pickBestWorksheet, sheetNameScore } from '../workbook-sheet-picker';
import { SourceBook } from '../source-book';
import { SheetGrid } from '../sheet-grid';
import { findHeaderColumn, findHeaderColumnSmartExact, findHeaderRow, vbaTrim } from '../vba-helpers';
import { REALPAGE_MAPPING_SETS } from './realpage-mapping';
import { realPageTemplate } from './realpage-templates';
import { stripToAlphanumeric, trimmedValue, unitWithoutBuilding } from './realpage-utils';

/**
 * RealPage LeaseCharges.bas: Generate_ETL_ResLeaseCharges_Sheet (Rent Roll + optional SSN Extract -> ETL_ResLeaseCharges).
 *
 * Differences to the MRI BostonPost macro: the Unit and Tenant columns are the "Rent Roll Header Mapping" (Lease Charges!R3:R4,
 * default Bldg/Unit and Name) instead of a list of known names, the charge table has up to 12 rows (O9:T20) and its column is looked
 * up from the header row down, and repeated header rows are recognised by the header names only.
 */

const SHEET = 'ETL_ResLeaseCharges';
const TENANT_HEADERS = ['Name', 'Tenant', 'Tenant Name', 'Resident', 'Resident Name', 'Person Name'];
const UNIT_HEADERS = ['Unit', 'Unit Code', 'Unit Number', 'Apt Nbr', 'AptNbr', 'Bldg/Unit'];
const PIVOT_HEADER_ROW = 3;
const MAX_CHARGE_ROWS = 12; // O9:T20
/** OneSite / Affordable Rent Roll reports often put the column header row below a multi-line title block. */
const RENT_ROLL_HEADER_SCAN_END = 50;

/** When the mapped header is "Rent" / "VOUCHERHOUSING", also try common RealPage Affordable Rent Roll column titles. */
const CHARGE_HEADER_ALIASES: Record<string, readonly string[]> = {
  rent: ['Actual Rent Charge', 'Rent', 'Lease Rent'],
  sub: ['Actual Subsidy Charge', 'VOUCHERHOUSING', 'Voucher Housing', 'Subsidy'],
  voucherhousing: ['Actual Subsidy Charge', 'VOUCHERHOUSING', 'Voucher Housing', 'Subsidy'],
};

interface ChargeColumn {
  name: string;
  code: string;
  subsidy: boolean;
  for50059: boolean;
}

function readCharges(ctx?: BuildContext): ChargeColumn[] {
  const rows = (ctx?.options?.mappings?.['lease-charges'] ?? REALPAGE_MAPPING_SETS.find((s) => s.id === 'lease-charges')!.defaults).slice(0, MAX_CHARGE_ROWS);
  const yes = (v: string | undefined): boolean => vbaTrim(v ?? '').toLowerCase() === 'yes';
  return rows
    .map((r) => ({ name: vbaTrim(r.source), code: vbaTrim(r.target), subsidy: yes(r.flags?.['subsidy']), for50059: yes(r.flags?.['for50059']) }))
    .filter((c) => c.name !== '' && c.code !== '');
}

/** CleanUnitCode: white space becomes "-", everything except letters, digits and "-" is dropped, dashes collapsed and trimmed. */
export function cleanUnitCodeLc(code: string): string {
  return code.replace(/\s+/g, '-').replace(/[^A-Za-z0-9-]/g, '').replace(/-+/g, '-').replace(/^-+/, '').replace(/-+$/, '');
}

/** Last name before the comma, first name after it without a trailing one-letter / "X." middle initial. */
export function splitLeaseTenantName(tenantName: string): { last: string; first: string } {
  const comma = tenantName.indexOf(',');
  const last = comma >= 0 ? vbaTrim(tenantName.slice(0, comma)) : tenantName;
  let first = comma >= 0 ? vbaTrim(tenantName.slice(comma + 1)) : '';
  const parts = first.split(' ');
  if (parts.length > 1) {
    const lastPart = parts[parts.length - 1];
    if (lastPart.length === 1 || /^[A-Za-z]\.$/.test(lastPart)) first = vbaTrim(parts.slice(0, -1).join(' '));
  }
  return { last, first };
}

const isHeaderValue = (val: string, headers: string[]): boolean => headers.some((h) => vbaTrim(val).toLowerCase() === h.toLowerCase());

function resolveChargeColumn(g: SheetGrid, headerRow: number, charge: ChargeColumn): number {
  const rowEnd = Math.min(headerRow + 5, RENT_ROLL_HEADER_SCAN_END);
  const names: string[] = [];
  const seen = new Set<string>();
  const add = (n: string) => {
    const k = vbaTrim(n).toLowerCase();
    if (k === '' || seen.has(k)) return;
    seen.add(k);
    names.push(n);
  };
  add(charge.name);
  for (const n of CHARGE_HEADER_ALIASES[charge.code.toLowerCase()] ?? []) add(n);
  for (const n of CHARGE_HEADER_ALIASES[charge.name.toLowerCase()] ?? []) add(n);

  for (const n of names) {
    let col = findHeaderColumn(g, n, headerRow, rowEnd);
    if (col === 0) col = findHeaderColumnSmartExact(g, n, headerRow, rowEnd);
    if (col > 0) return col;
  }
  return 0;
}

const RENT_ROLL_SHEET_HINTS = {
  bonus: [/rent roll/, /rentroll/, /^sheet1$/i],
  penalty: [/^index$/i, /summary/, /compliance/],
};

function resolveRentRollSheet(
  book: SourceBook,
  unitHeaderName: string,
  tenantHeaderName: string,
  charges: ChargeColumn[],
): { grid: SheetGrid; headerRow: number; unitCol: number; tenantCol: number; sheetName: string } | null {
  const picked = pickBestWorksheet(book, (g, sheetName) => {
    const unitCol = findHeaderColumn(g, unitHeaderName, 1, RENT_ROLL_HEADER_SCAN_END);
    const tenantCol = findHeaderColumn(g, tenantHeaderName, 1, RENT_ROLL_HEADER_SCAN_END);
    if (unitCol === 0 || tenantCol === 0) return null;
    const headerRow = findHeaderRow(g, unitHeaderName, 1, RENT_ROLL_HEADER_SCAN_END);
    if (headerRow === 0) return null;
    const chargeHits = charges.filter((c) => resolveChargeColumn(g, headerRow, c) > 0).length;
    if (chargeHits === 0) return null;
    let score = 40 + chargeHits * 15;
    score += sheetNameScore(sheetName, RENT_ROLL_SHEET_HINTS);
    const dataRows = dataRowCountAfterHeader(g, headerRow, unitCol);
    score += Math.min(20, Math.floor(dataRows / 5));
    return { score, dataRows, detail: { headerRow, unitCol, tenantCol } };
  });
  if (!picked) return null;
  return {
    grid: picked.grid,
    headerRow: picked.detail.headerRow,
    unitCol: picked.detail.unitCol,
    tenantCol: picked.detail.tenantCol,
    sheetName: picked.sheetName,
  };
}

export function buildLeaseChargesRealPage(books: SourceBook[], ctx?: BuildContext): EtlModuleResult {
  const out = new EtlSheetBuilder(SHEET, realPageTemplate(SHEET));
  const log: string[] = [];
  const issues: ErrorEntry[] = [];
  const result = (): EtlModuleResult => ({ tables: [out.build()], issues, log });
  const fail = (column: string, message: string, file = '') => {
    issues.push({ sheet: SHEET, column, row: 0, message, ...(file ? { file } : {}) });
    log.push(file ? `${file}: skipped (${message})` : message);
  };

  const goLive = parseGoLive(ctx?.options?.values?.['goLiveDate']);
  if (!goLive) {
    fail('From_Date', 'Go Live Date is not valid.');
    return result();
  }
  const fromDate = utcDate(goLive.getUTCFullYear(), goLive.getUTCMonth() + 1, 1);

  const unitHeaderName = vbaTrim(ctx?.options?.values?.['unitHeader'] ?? 'Bldg/Unit');
  const tenantHeaderName = vbaTrim(ctx?.options?.values?.['tenantHeader'] ?? 'Name');
  if (unitHeaderName === '' || tenantHeaderName === '') {
    fail('Ext_Ref_Tenant_Id', 'Please enter both the Unit and the Tenant header names of the Rent Roll (Rent Roll Header Mapping).');
    return result();
  }
  const charges = readCharges(ctx);

  const ssnKeys = new Set<string>();
  let hasSsn = false;
  for (const b of books.filter((x) => x.role === 'ssn')) {
    const pivot = b.sheet('Pivot');
    if (!pivot) {
      log.push(`${b.name}: SSN Extract file or 'Pivot' sheet not found. Proceeding without SSN comparison for this file.`);
      continue;
    }
    const typeCol = findHeaderColumn(pivot, 'Type of Resident', PIVOT_HEADER_ROW);
    const firstCol = findHeaderColumn(pivot, 'First Name', PIVOT_HEADER_ROW);
    const lastCol = findHeaderColumn(pivot, 'Last Name', PIVOT_HEADER_ROW);
    if (typeCol === 0 || firstCol === 0 || lastCol === 0) {
      log.push(`${b.name}: required columns missing in the SSN Pivot sheet. Skipping SSN comparison for this file.`);
      continue;
    }
    hasSsn = true;
    const last = pivot.lastRowInColumn(lastCol);
    for (let i = PIVOT_HEADER_ROW + 1; i <= last; i++) {
      if (trimmedValue(pivot, i, typeCol) !== 'Head of household') continue;
      const f = trimmedValue(pivot, i, firstCol).toLowerCase();
      const l = trimmedValue(pivot, i, lastCol).toLowerCase();
      if (f !== '' && l !== '') ssnKeys.add(`${l}|${f}`);
    }
  }

  const rentRolls = books.filter((b) => b.role === 'rentroll');
  if (rentRolls.length === 0) log.push('No Rent Roll provided.');

  for (const book of rentRolls) {
    const prop = resolveReportProperty(book.name, ctx, rentRolls.length, SHEET, log, issues);
    if (prop === null) continue;
    const located = resolveRentRollSheet(book, unitHeaderName, tenantHeaderName, charges);
    if (!located) {
      fail('Ext_Ref_Tenant_Id', `Rent Roll headers not found (need '${unitHeaderName}', '${tenantHeaderName}', and at least one charge column).`, book.name);
      continue;
    }
    const { grid: g, headerRow, unitCol, tenantCol, sheetName } = located;
    if (book.sheetNames.length > 1) {
      log.push(`${book.name}: using worksheet "${sheetName}" (scanned ${book.sheetNames.length} tabs).`);
    }

    const cols = charges.map((c) => ({ ...c, col: resolveChargeColumn(g, headerRow, c) })).filter((c) => c.col > 0);
    if (cols.length === 0) {
      fail(
        'Charge_Code',
        `None of the charge columns (${charges.map((c) => c.name).join(', ')}) was found in the Rent Roll. For Affordable GPR reports, map "Actual Rent Charge" and "Actual Subsidy Charge" on Source to Voyager Mapping (or keep the default Rent / Voucher entries — the tool will match those column names too).`,
        book.name,
      );
      continue;
    }

    const last = g.lastRowInColumn(unitCol);
    let added = 0;
    for (let i = headerRow + 1; i <= last; i++) {
      const unitVal = trimmedValue(g, i, unitCol);
      const tenantName = trimmedValue(g, i, tenantCol);
      if (unitVal === '' || tenantName === '') continue;
      if (isHeaderValue(unitVal, UNIT_HEADERS) || isHeaderValue(tenantName, TENANT_HEADERS)) continue;
      const unitCode = cleanUnitCodeLc(unitWithoutBuilding(unitVal));
      const { last: tLast, first: tFirst } = splitLeaseTenantName(tenantName);
      const inSsn = hasSsn && ssnKeys.has(`${tLast}|${tFirst}`.toLowerCase());
      for (const ch of cols) {
        const amt = g.isError(i, ch.col) ? null : g.value(i, ch.col);
        if (amt === null || amt === '' || amt === 0) continue;
        if (inSsn && !ch.for50059) continue;
        out.startRow(prop);
        out.setString('Ext_Ref_Tenant_Id', stripToAlphanumeric(unitCode + tLast + tFirst));
        out.setString('Charge_Code', ch.code);
        out.setVariant('Amount', amt);
        if (ch.subsidy && out.col('Is_Hold') >= 0) out.setRaw('Is_Hold', -1);
        out.setRaw('From_Date', fromDate);
        out.setString('Property_Code', prop);
        added++;
      }
    }
    log.push(`${book.name}: ${added} charge(s) for ${prop}${cols.length > 0 ? ` (${cols.map((c) => c.name).join(', ')})` : ''}.`);
  }
  return result();
}