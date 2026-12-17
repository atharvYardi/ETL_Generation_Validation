import { ErrorEntry, EtlModuleResult } from '../../models/etl.models';
import { EtlSheetBuilder } from '../etl-template';
import { buildCommUnits, cleanUnitCode } from '../modules/unit.etl';
import { cleanCurrencyToInteger, tenantKey } from '../modules/aff-units.etl';
import { propertyCodeFallback } from '../modules/sources-reasons.etl';
import { BuildContext, propertyFromFileName } from '../property-lookup';
import { SheetGrid } from '../sheet-grid';
import { SourceBook } from '../source-book';
import { cstr, findHeaderColumn, vbaTrim } from '../vba-helpers';
import { unitWithoutBuilding } from './realpage-utils';
import { realPageTemplate } from './realpage-templates';
import { withMarketRentColumn } from './rent-column';

/**
 * RealPage AffUnit50059.Generate_ETL_AffUnits_Sheet -> ETL_AffUnits.
 *
 * The macro is the MRI BostonPost AffUnits macro with one difference: the Rent Roll's Unit and Tenant columns are the header names
 * typed on the AffUnit_Filter sheet (Q14 "Bldg/Unit", Q15 "Name"; options `unitHeader` / `tenantHeader` here) and are looked up
 * exactly (rows 1-20, case-insensitive), instead of the Boston list of alternative names. When a Rent Roll is given and a header
 * is blank or not found the macro stops before it writes anything, so the Compliance Workbook is skipped here.
 */
const SHEET = 'ETL_AffUnits';
const DEFAULT_UNIT_HEADER = 'Bldg/Unit';
const DEFAULT_TENANT_HEADER = 'Name';

const cellText = (g: SheetGrid, r: number, c: number): string => (g.isError(r, c) ? '' : vbaTrim(cstr(g.value(r, c))));

type RentRollRead = { units: Map<string, string> } | { error: string };

/** Rent Roll: Unit_Code -> tenant name (first row of a unit wins; the macro reads from row 2). */
function readRentRoll(book: SourceBook, unitHeader: string, tenantHeader: string): RentRollRead {
  const g = book.firstSheet();
  if (!g) return { error: 'the Rent Roll has no sheet.' };
  if (unitHeader === '' || tenantHeader === '') return { error: 'Please enter both Unit and Tenant header names for the Rent Roll.' };
  const cUnit = findHeaderColumn(g, unitHeader, 1);
  const cTenant = findHeaderColumn(g, tenantHeader, 1);
  if (cUnit === 0) return { error: `Unit header '${unitHeader}' not found in Rent Roll.` };
  if (cTenant === 0) return { error: `Tenant header '${tenantHeader}' not found in Rent Roll.` };
  const units = new Map<string, string>();
  const last = g.lastRowInColumn(cUnit);
  for (let i = 2; i <= last; i++) {
    const unit = cleanUnitCode(unitWithoutBuilding(cellText(g, i, cUnit)));
    const tenant = cellText(g, i, cTenant);
    if (unit !== '' && tenant !== '' && !units.has(unit)) units.set(unit, tenant);
  }
  return { units };
}

/** SSN Extract: head-of-household "last|first" -> Aff Unit (Pivot sheet, header row 3) and the contract number (Baseline!A1, characters 203-213). */
function readSsn(book: SourceBook, log: string[], issues: ErrorEntry[]): { heads: Map<string, string>; contract: string } | null {
  const pivot = book.sheet('Pivot');
  const baseline = book.sheet('Baseline');
  if (!pivot || !baseline) {
    log.push(`${book.name}: Pivot or Baseline sheet missing in the SSN Extract. Alternate_Id and contract info will be skipped.`);
    return null;
  }
  const full = cstr(baseline.value(1, 1) as never);
  if (full.length < 213) {
    const message = `Baseline A1 of ${book.name} does not contain enough characters (213 needed) to extract the contract number.`;
    issues.push({ sheet: SHEET, column: 'Contract_Number', row: 0, message, file: book.name });
    log.push(`${book.name}: ${message} Alternate_Id and contract info will be skipped.`);
    return null;
  }
  const HEADER_ROW = 3;
  const cType = findHeaderColumn(pivot, 'Type of Resident', HEADER_ROW);
  const cFirst = findHeaderColumn(pivot, 'First Name', HEADER_ROW);
  const cLast = findHeaderColumn(pivot, 'Last Name', HEADER_ROW);
  const cAff = findHeaderColumn(pivot, 'Aff Unit', HEADER_ROW);
  if (cType === 0 || cFirst === 0 || cLast === 0 || cAff === 0) {
    const message = `One or more required headers (Type of Resident, First Name, Last Name, Aff Unit) were not found in the SSN Extract "Pivot" sheet of ${book.name}.`;
    issues.push({ sheet: SHEET, column: 'Alternate_Id', row: 0, message, file: book.name });
    log.push(`${book.name}: ${message} Alternate_Id and contract info will be skipped.`);
    return null;
  }
  const heads = new Map<string, string>();
  const last = pivot.lastRowInColumn(cLast);
  for (let i = HEADER_ROW + 1; i <= last; i++) {
    if (cellText(pivot, i, cType) !== 'Head of household') continue;
    const key = `${cellText(pivot, i, cLast).toLowerCase()}|${cellText(pivot, i, cFirst).toLowerCase()}`;
    if (!heads.has(key)) heads.set(key, cellText(pivot, i, cAff));
  }
  return { heads, contract: full.slice(202, 213) };
}

/** The file of `books` that belongs to the property: its code in the file name; the only file when just one was uploaded. */
function fileOfProperty(books: SourceBook[], code: string, ctx: BuildContext | undefined): SourceBook | null {
  const mine = books.filter((b) => propertyFromFileName(b.name, ctx?.lookup ?? null)?.code.toLowerCase() === code.toLowerCase());
  if (mine.length > 0) return mine[0];
  return books.length === 1 ? books[0] : null;
}

export function buildAffUnitsRealPage(compliance: SourceBook[], rentRolls: SourceBook[], ssns: SourceBook[], ctx?: BuildContext): EtlModuleResult {
  const out = new EtlSheetBuilder(SHEET, realPageTemplate(SHEET));
  const issues: ErrorEntry[] = [];
  const log: string[] = [];
  const values = ctx?.options?.values;
  const unitHeader = vbaTrim(values?.['unitHeader'] ?? DEFAULT_UNIT_HEADER);
  const tenantHeader = vbaTrim(values?.['tenantHeader'] ?? DEFAULT_TENANT_HEADER);
  const fail = (file: string, column: string, message: string) => {
    issues.push({ sheet: SHEET, column, row: 0, message, file });
    log.push(`${file}: skipped (${message})`);
  };

  if (compliance.length === 0) log.push('AffUnits: no Compliance Workbook was provided.');

  for (const book of compliance) {
    const src = book.sheet('AMI & Unit Type Mapping');
    if (!src) {
      fail(book.name, 'Unit_Code', "'AMI & Unit Type Mapping' sheet not found in the Compliance workbook.");
      continue;
    }
    const cols = {
      'Property Code': findHeaderColumn(src, 'Property Code', 1),
      'Unit Code': findHeaderColumn(src, 'Unit Code', 1),
      'Utility Allowance (UA)': findHeaderColumn(src, 'Utility Allowance (UA)', 1),
      'Market Unit Rent': findHeaderColumn(src, 'Market Unit Rent', 1),
      'Bedroom Size': findHeaderColumn(src, 'Bedroom Size', 1),
      'Accessibility (mobility, vision, hearing)': findHeaderColumn(src, 'Accessibility (mobility, vision, hearing)', 1),
    };
    const missing = Object.entries(cols).find(([, c]) => c === 0);
    if (missing) {
      fail(book.name, 'Unit_Code', `'${missing[0]}' column not found in the AMI & Unit Type Mapping sheet.`);
      continue;
    }
    const cProp = cols['Property Code'];
    const cUnit = cols['Unit Code'];
    const cUa = cols['Utility Allowance (UA)'];
    const cRent = cols['Market Unit Rent'];
    const cBeds = cols['Bedroom Size'];
    const cAccess = cols['Accessibility (mobility, vision, hearing)'];

    // the Rent Roll is opened (and its header names checked) before anything is written
    const hasInputs = rentRolls.length > 0 && ssns.length > 0;
    let rr: Map<string, string> | null = null;
    let rrBook: SourceBook | null = null;
    let ssnBook: SourceBook | null = null;

    // Tool addition: the sheet's "Property Code" is =Property Control!B3 (0 while it is blank); see propertyCodeFallback.
    let fallback: string | null | undefined;
    const fallbackCode = () => (fallback === undefined ? (fallback = propertyCodeFallback(book, ctx, SHEET, log, issues)) : fallback);

    const first = out.rows.length;
    const lastRow = src.lastRowInColumn(1);
    let propertyOfBook = '';
    const written: { unit: string; row: number }[] = [];
    for (let i = 2; i <= lastRow; i++) {
      const unit = cleanUnitCode(cellText(src, i, cUnit));
      if (unit === '') continue;
      let code = cellText(src, i, cProp);
      if (code === '' || code === '0') code = fallbackCode() ?? code;
      if (propertyOfBook === '' && code !== '') propertyOfBook = code;

      out.startRow(code);
      out.setString('Unit_Code', unit);
      out.setVariant('Bedrooms', src.isError(i, cBeds) ? null : src.value(i, cBeds));
      out.setString('Property_Code', code);
      out.setString('Utility_Allowance', cleanCurrencyToInteger(src.isError(i, cUa) ? null : src.value(i, cUa)), true);

      const access = cellText(src, i, cAccess).toLowerCase();
      if (access.includes('mobility')) out.setString('Is_Mobility_Impaired', 'Y');
      if (access.includes('hearing')) out.setString('Is_Hearing_Impaired', 'Y');
      if (access.includes('vision')) out.setString('Is_Visually_Impaired', 'Y');
      written.push({ unit, row: i });
    }

    // ---- Alternate_Id / Contract_Number / Contract_Rent (only with both a Rent Roll and an SSN Extract) ----
    const code = propertyOfBook;
    if (rentRolls.length > 0 && code !== '') rrBook = fileOfProperty(rentRolls, code, ctx);
    if (ssns.length > 0 && code !== '') ssnBook = fileOfProperty(ssns, code, ctx);
    if (hasInputs && (!rrBook || !ssnBook)) {
      log.push(`${book.name}: ${!rrBook ? 'no Rent Roll' : 'no SSN Extract'} found for property ${code || '(unknown)'}; Alternate_Id, Contract_Number and Contract_Rent are left blank.`);
    } else if (!hasInputs && (rentRolls.length > 0 || ssns.length > 0)) {
      log.push(`${book.name}: Alternate_Id, Contract_Number and Contract_Rent need both a Rent Roll and an SSN Extract; they are left blank.`);
    }

    if (rrBook && ssnBook) {
      const read = readRentRoll(rrBook, unitHeader, tenantHeader);
      if ('error' in read) {
        // the macro stops here (CleanExit) before it fills the sheet, so nothing of this workbook is generated
        out.rows.length = first;
        fail(rrBook.name, 'Unit_Code', read.error);
        continue;
      }
      rr = read.units;
    }
    const ssn = ssnBook && rr ? readSsn(ssnBook, log, issues) : null;

    let withAlt = 0;
    if (rr && ssn) {
      const altCol = out.col('Alternate_Id');
      const contractCol = out.col('Contract_Number');
      const rentCol = out.col('Contract_Rent');
      written.forEach((w, k) => {
        const row = out.rows[first + k];
        const tenant = rr.get(w.unit);
        const alt = tenant !== undefined ? (ssn.heads.get(tenantKey(tenant)) ?? '') : '';
        if (alt === '') return;
        row[altCol] = alt;
        row[contractCol] = ssn.contract;
        // Contract_Rent: Market Unit Rent of the first row whose cleaned column C (the macro's fixed column) equals the unit code
        for (let m = 2; m <= lastRow; m++) {
          if (cleanUnitCode(cellText(src, m, 3)) === w.unit) {
            row[rentCol] = src.isError(m, cRent) ? null : (src.value(m, cRent) as never);
            break;
          }
        }
        withAlt++;
      });
    }
    log.push(`${book.name}: ${written.length} affordable unit row(s)${rr && ssn ? `, ${withAlt} with Alternate_Id` : ''}.`);
  }
  return { tables: [out.build()], issues, log };
}

/**
 * RealPage Unit module: CommUnits (the Boston macro, identical in the RealPage workbook) and/or AffUnits (RealPage macro) from the
 * same Compliance Workbooks, selected by `options.objects` exactly like the Boston Unit module.
 */
export function buildUnitModuleRealPage(books: SourceBook[], ctx?: BuildContext): EtlModuleResult {
  const objects = ctx?.options?.objects ?? {};
  const wantComm = objects['communits'] !== false;
  const wantAff = objects['affunits'] === true;
  const notes: string[] = [];
  const compliance = withMarketRentColumn(books.filter((b) => b.role !== 'rentroll' && b.role !== 'ssn'), ctx?.options?.values?.['rentHeader'], notes);

  const comm: EtlModuleResult = wantComm ? buildCommUnits(compliance, ctx) : { tables: [new EtlSheetBuilder('ETL_CommUnits').build()], issues: [], log: [] };
  comm.log = [...notes, ...comm.log];
  if (!wantAff) return comm;
  const aff = buildAffUnitsRealPage(
    compliance,
    books.filter((b) => b.role === 'rentroll'),
    books.filter((b) => b.role === 'ssn'),
    ctx,
  );
  return { tables: [...comm.tables, ...aff.tables], issues: [...comm.issues, ...aff.issues], log: [...comm.log, ...aff.log] };
}
