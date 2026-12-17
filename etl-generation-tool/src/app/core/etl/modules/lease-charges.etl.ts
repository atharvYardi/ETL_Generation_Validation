import { MAPPING_SETS } from '../../mapping/mapping.models';
import { ErrorEntry, EtlModuleResult } from '../../models/etl.models';
import { EtlSheetBuilder } from '../etl-template';
import { utcDate } from '../excel-dates';
import { BuildContext } from '../property-lookup';
import { SourceBook } from '../source-book';
import { alphanumericOnly, cstr, findHeaderColumn, findHeaderColumnDynamic, findHeaderRowDynamic, vbaTrim } from '../vba-helpers';
import { resolveReportProperty } from './report-property';
import { cleanUnitCodeSD, parseGoLive } from './security-deposit.etl';

/**
 * LeaseCharges.Generate_ETL_ResLeaseCharges_Sheet: Rent Roll (+ optional SSN Extract) -> ETL_ResLeaseCharges.
 * The workbook's 'Lease Charges' sheet holds C8 (Rent Roll), C16 (SSN Extract), C11 (Property Code), C13 (Go Live Date) and the
 * charge table O9:T13 (Rent Roll column, Charge Code, Is Subsidy, Applicable for 50059); here the table is the "Lease charge settings"
 * mapping set and the Property Code comes from the file name of each Rent Roll (see report-property.ts).
 */

const SHEET = 'ETL_ResLeaseCharges';
const TENANT_HEADERS = ['Name', 'Tenant', 'Tenant Name', 'Resident', 'Resident Name', 'Person Name'];
const UNIT_HEADERS = ['Unit', 'Unit Code', 'Unit Number', 'Apt Nbr', 'AptNbr'];
const PIVOT_HEADER_ROW = 3;

interface ChargeColumn {
  name: string;
  code: string;
  subsidy: boolean;
  for50059: boolean;
}

function readCharges(ctx?: BuildContext): ChargeColumn[] {
  const rows = ctx?.options?.mappings?.['lease-charges'] ?? MAPPING_SETS.find((s) => s.id === 'lease-charges')!.defaults;
  const yes = (v: string | undefined) => vbaTrim(v ?? '').toLowerCase() === 'yes';
  return rows
    .map((r) => ({ name: vbaTrim(r.source), code: vbaTrim(r.target), subsidy: yes(r.flags?.['subsidy']), for50059: yes(r.flags?.['for50059']) }))
    .filter((c) => c.name !== '' && c.code !== '');
}

/** "Last, First M" -> last name and first name without a trailing one-letter / "X." middle initial. */
export function splitTenantName(tenantName: string): { last: string; first: string } {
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

export function buildLeaseCharges(books: SourceBook[], ctx?: BuildContext): EtlModuleResult {
  const out = new EtlSheetBuilder(SHEET);
  const log: string[] = [];
  const issues: ErrorEntry[] = [];
  const fail = (column: string, message: string, file = '') => {
    issues.push({ sheet: SHEET, column, row: 0, message, ...(file ? { file } : {}) });
    log.push(file ? `${file}: skipped (${message})` : message);
  };

  const goLive = parseGoLive(ctx?.options?.values?.['goLiveDate']);
  if (!goLive) {
    fail('From_Date', 'Go Live Date is not valid.');
    return { tables: [out.build()], issues, log };
  }
  const fromDate = utcDate(goLive.getUTCFullYear(), goLive.getUTCMonth() + 1, 1);

  const rentRolls = books.filter((b) => b.role === 'rentroll');
  const charges = readCharges(ctx);
  if (charges.length === 0) {
    fail('Charge_Code', 'The Lease charge settings mapping has no row with both a Rent Roll column and a Charge Code.');
    return { tables: [out.build()], issues, log };
  }

  // SSN Extract (optional, Pivot sheet): heads of household that are 50059 tenants
  const ssnKeys = new Set<string>();
  let hasSsn = false;
  for (const b of books.filter((x) => x.role === 'ssn')) {
    const pivot = b.sheet('Pivot');
    if (!pivot) {
      log.push(`${b.name}: no 'Pivot' sheet; proceeding without the SSN comparison for this file.`);
      continue;
    }
    const typeCol = findHeaderColumn(pivot, 'Type of Resident', PIVOT_HEADER_ROW);
    const firstCol = findHeaderColumn(pivot, 'First Name', PIVOT_HEADER_ROW);
    const lastCol = findHeaderColumn(pivot, 'Last Name', PIVOT_HEADER_ROW);
    if (typeCol === 0 || firstCol === 0 || lastCol === 0) {
      log.push(`${b.name}: required columns missing in the SSN Pivot sheet; skipping the SSN comparison for this file.`);
      continue;
    }
    hasSsn = true;
    const last = pivot.lastRowInColumn(lastCol);
    for (let i = PIVOT_HEADER_ROW + 1; i <= last; i++) {
      if (vbaTrim(cstr(pivot.value(i, typeCol))) !== 'Head of household') continue;
      const f = vbaTrim(cstr(pivot.value(i, firstCol))).toLowerCase();
      const l = vbaTrim(cstr(pivot.value(i, lastCol))).toLowerCase();
      if (f !== '' && l !== '') ssnKeys.add(`${l}|${f}`);
    }
  }

  for (const book of rentRolls) {
    const g = book.firstSheet();
    if (!g) {
      log.push(`${book.name}: skipped (no sheet).`);
      continue;
    }
    const prop = resolveReportProperty(book.name, ctx, rentRolls.length, SHEET, log, issues);
    if (prop === null) continue;

    const tenantCol = findHeaderColumnDynamic(g, TENANT_HEADERS);
    const unitCol = findHeaderColumnDynamic(g, UNIT_HEADERS);
    if (tenantCol === 0 || unitCol === 0) {
      fail('Ext_Ref_Tenant_Id', 'Unable to locate the Tenant or Unit column in the Rent Roll.', book.name);
      continue;
    }
    const headerRow = findHeaderRowDynamic(g, UNIT_HEADERS);
    if (headerRow === 0) {
      fail('Ext_Ref_Tenant_Id', 'Unit column header not found in the Rent Roll.', book.name);
      continue;
    }

    const cols = charges
      .map((c) => ({ ...c, col: findHeaderColumn(g, c.name, headerRow) }))
      .filter((c) => c.col > 0);
    if (cols.length === 0) {
      fail('Charge_Code', `None of the charge columns (${charges.map((c) => c.name).join(', ')}) was found in the Rent Roll.`, book.name);
      continue;
    }

    let added = 0;
    const last = g.lastRowInColumn(tenantCol);
    for (let i = headerRow + 1; i <= last; i++) {
      const tenantName = vbaTrim(cstr(g.value(i, tenantCol)));
      const unitCode = cleanUnitCodeSD(vbaTrim(cstr(g.value(i, unitCol))));
      if (isHeaderValue(tenantName, TENANT_HEADERS) || isHeaderValue(unitCode, UNIT_HEADERS)) continue; // repeated header rows
      if (tenantName === '' || unitCode === '' || tenantName.toLowerCase().includes('vacant')) continue;

      const { last: tLast, first: tFirst } = splitTenantName(tenantName);
      const inSsn = hasSsn && ssnKeys.has(`${tLast}|${tFirst}`.toLowerCase());
      for (const ch of cols) {
        const amt = g.isError(i, ch.col) ? null : g.value(i, ch.col);
        if (amt === null || amt === '' || amt === 0) continue;
        if (inSsn && !ch.for50059) continue; // 50059 tenants only get the charges marked "Applicable for 50059"
        out.startRow(prop);
        out.setString('Ext_Ref_Tenant_Id', alphanumericOnly(unitCode + tLast + tFirst));
        out.setString('Charge_Code', ch.code);
        out.setVariant('Amount', amt);
        if (ch.subsidy && out.col('Is_Hold') >= 0) out.setRaw('Is_Hold', -1);
        out.setRaw('From_Date', fromDate);
        out.setString('Property_Code', prop, true);
        added++;
      }
    }
    log.push(`${book.name}: ${added} charge(s) for ${prop} (${cols.map((c) => c.name).join(', ')}).`);
  }
  if (rentRolls.length === 0) log.push('No Rent Roll provided.');
  return { tables: [out.build()], issues, log };
}
