import { ErrorEntry, EtlModuleResult } from '../../models/etl.models';
import { EtlSheetBuilder } from '../etl-template';
import { BuildContext, propertyFromFileName } from '../property-lookup';
import { SheetGrid } from '../sheet-grid';
import { SourceBook } from '../source-book';
import { cstr, findHeaderColumn, findHeaderColumnDynamic, vbaIsNumeric, vbaTrim } from '../vba-helpers';
import { propertyCodeFallback } from './sources-reasons.etl';
import { buildCommUnits, cleanUnitCode } from './unit.etl';

/**
 * Sheet18.Generate_ETL_AffUnits_Sheet -> ETL_AffUnits. The Compliance Workbook ("AMI & Unit Type Mapping" sheet) is the only
 * required source, the same file the CommUnits ETL is made from: Unit_Code, Bedrooms, Property_Code, Utility_Allowance and the
 * accessibility flags. With a Rent Roll and an SSN Extract (50059 property) the Alternate_Id (Aff Unit of the head of household),
 * the Contract_Number (SSN Extract "Baseline"!A1, characters 203-213) and the Contract_Rent (Market Unit Rent) are filled as well.
 *
 * The macro handles one Compliance Workbook per run. Here every Compliance Workbook is one property; its Rent Roll and SSN
 * Extract are the files of the same property (property code in the file name), or the only ones uploaded.
 */
const SHEET = 'ETL_AffUnits';

/** Sheet18.CleanCurrencyToInteger: "$1,234.56" -> "1234"; text that is not a number stays as it is (without $ and commas). */
export function cleanCurrencyToInteger(v: string | number | boolean | Date | null): string {
  let s = vbaTrim(cstr(v as never).replace(/\$/g, '').replace(/,/g, ''));
  if (vbaIsNumeric(s)) s = String(Math.floor(Number(s)));
  return s;
}

/** "Lastname, Firstname M" -> "lastname|firstname" (a trailing middle initial is dropped, like the macro). */
export function tenantKey(name: string): string {
  const comma = name.indexOf(',');
  const last = comma > 0 ? vbaTrim(name.slice(0, comma)) : name;
  let first = comma > 0 ? vbaTrim(name.slice(comma + 1)) : '';
  const parts = first.split(' ');
  if (parts.length > 1) {
    const lastPart = vbaTrim(parts[parts.length - 1]);
    if (lastPart.length === 1 || /^[A-Za-z]\.$/.test(lastPart)) first = parts.slice(0, -1).join(' ');
  }
  return `${last.toLowerCase()}|${first.toLowerCase()}`;
}

const cellText = (g: SheetGrid, r: number, c: number): string => (g.isError(r, c) ? '' : vbaTrim(cstr(g.value(r, c))));

/** Rent Roll: Unit_Code -> tenant name (first row of a unit wins). Null when its columns cannot be found. */
function readRentRoll(book: SourceBook, log: string[]): Map<string, string> | null {
  const g = book.firstSheet();
  if (!g) return null;
  const cTenant = findHeaderColumnDynamic(g, ['Name', 'Tenant', 'Tenant Name', 'Resident', 'Resident Name']);
  const cUnit = findHeaderColumnDynamic(g, ['Unit', 'Unit Code', 'Unit Number', 'Apt Nbr']);
  if (cTenant === 0 || cUnit === 0) {
    log.push(`${book.name}: Unable to find Tenant Name or Unit Code columns in the Rent Roll; Alternate_Id is left blank.`);
    return null;
  }
  const map = new Map<string, string>();
  const last = g.lastRowInColumn(cUnit);
  for (let i = 2; i <= last; i++) {
    const unit = cleanUnitCode(cellText(g, i, cUnit));
    const tenant = cellText(g, i, cTenant);
    if (unit !== '' && tenant !== '' && !map.has(unit)) map.set(unit, tenant);
  }
  return map;
}

/** SSN Extract: head-of-household "last|first" -> Aff Unit (Pivot sheet, header row 3) and the contract number (Baseline!A1). */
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

export function buildAffUnits(compliance: SourceBook[], rentRolls: SourceBook[], ssns: SourceBook[], ctx?: BuildContext): EtlModuleResult {
  const out = new EtlSheetBuilder(SHEET);
  const issues: ErrorEntry[] = [];
  const log: string[] = [];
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

    // Tool addition: the sheet's "Property Code" is =Property Control!B3 (0 while it is blank); see propertyCodeFallback.
    let fallback: string | null | undefined;
    const fallbackCode = () => (fallback === undefined ? (fallback = propertyCodeFallback(book, ctx, SHEET, log, issues)) : fallback);

    const first = out.rows.length;
    const lastRow = src.lastRowInColumn(1);
    let propertyOfBook = '';
    // (unit code, row of the Compliance sheet) of every row written, for the Contract_Rent lookup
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
    let withAlt = 0;
    const code = propertyOfBook;
    const rrBook = rentRolls.length > 0 && code !== '' ? fileOfProperty(rentRolls, code, ctx) : null;
    const ssnBook = ssns.length > 0 && code !== '' ? fileOfProperty(ssns, code, ctx) : null;
    if ((rentRolls.length > 0 || ssns.length > 0) && (!rrBook || !ssnBook)) {
      log.push(`${book.name}: ${!rrBook ? 'no Rent Roll' : 'no SSN Extract'} found for property ${code || '(unknown)'}; Alternate_Id, Contract_Number and Contract_Rent are left blank.`);
    }
    const rr = rrBook ? readRentRoll(rrBook, log) : null;
    const ssn = ssnBook && rr ? readSsn(ssnBook, log, issues) : null;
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
        // Contract_Rent: Market Unit Rent of the first Compliance row with the same cleaned unit code
        for (let m = 2; m <= lastRow; m++) {
          if (cleanUnitCode(cellText(src, m, cUnit)) === w.unit) {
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
 * The Unit module: CommUnits and/or AffUnits from the same Compliance Workbooks. `options.objects` says which ETL objects are
 * ticked (CommUnits is on unless it is switched off; AffUnits only when it is ticked). The table order is fixed (CommUnits, then
 * AffUnits) so the output file names line up with the tables; an object that is off gives an empty table that is not exported.
 */
export function buildUnitModule(books: SourceBook[], ctx?: BuildContext): EtlModuleResult {
  const objects = ctx?.options?.objects ?? {};
  const wantComm = objects['communits'] !== false;
  const wantAff = objects['affunits'] === true;
  const compliance = books.filter((b) => b.role !== 'rentroll' && b.role !== 'ssn');

  const comm: EtlModuleResult = wantComm ? buildCommUnits(compliance, ctx) : { tables: [new EtlSheetBuilder('ETL_CommUnits').build()], issues: [], log: [] };
  if (!wantAff) return comm;
  const aff = buildAffUnits(
    compliance,
    books.filter((b) => b.role === 'rentroll'),
    books.filter((b) => b.role === 'ssn'),
    ctx,
  );
  return { tables: [...comm.tables, ...aff.tables], issues: [...comm.issues, ...aff.issues], log: [...comm.log, ...aff.log] };
}
