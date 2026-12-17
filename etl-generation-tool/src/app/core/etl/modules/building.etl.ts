import { ErrorEntry, EtlModuleResult } from '../../models/etl.models';
import { formatMdy, parseVbaDateString } from '../excel-dates';
import { EtlSheetBuilder } from '../etl-template';
import { SheetGrid } from '../sheet-grid';
import { SourceBook } from '../source-book';
import { cstr, vbaTrim } from '../vba-helpers';
import { US_STATES } from './property.etl';
import { BuildContext, buildingAddresses } from '../property-lookup';
import { propertyCodeOf } from './sources-reasons.etl';

/**
 * Building.Populate_ETL_Aff_Building - Compliance Workbook folder (Main_Filter!C13), sheet "Building Info" -> ETL_Aff_Building.
 * Followed by Sheet5.Validate_Aff_Building (see table-validator.ts).
 */
const SHEET = 'ETL_Aff_Building';

const STATE_BY_LOWER = new Map(Object.entries(US_STATES).map(([k, v]) => [k.toLowerCase(), v]));

/** Building.CleanState */
export function cleanState(stateValue: string): string {
  const s = vbaTrim(stateValue);
  if (s === '') return '';
  if (s.length === 2) return s.toUpperCase();
  const lower = s.toLowerCase();
  return STATE_BY_LOWER.get(lower) ?? lower.toUpperCase();
}

/** Building.FormatDate(val, default1900): returns the text the macro writes ("m/d/yyyy" or ""). */
export function formatDateText(val: string | number | boolean | Date | null, default1900: boolean): string {
  if (val instanceof Date) return formatMdy(val);
  if (typeof val === 'string') {
    const d = parseVbaDateString(val);
    if (d) return formatMdy(d);
  }
  // IsNumeric(val) And Len(val) = 4  (a bare year). IsNumeric(Empty) is True but Len = 0.
  if (val !== null && typeof val !== 'boolean') {
    const text = cstr(val);
    const numeric = typeof val === 'number' || /^\s*[+-]?(\d+(\.\d*)?|\.\d+)([eE][+-]?\d+)?\s*$/.test(text);
    if (numeric && text.length === 4) return `1/1/${text}`;
  }
  return default1900 ? '1/1/1900' : '';
}

/** Building.FindHeaderColumn: row 2 only, Trim(LCase(cell)) = LCase(name). */
function headerCol(g: SheetGrid, name: string): number {
  const target = name.toLowerCase();
  for (let c = 1; c <= g.maxCol; c++) {
    if (g.isError(2, c)) continue;
    if (vbaTrim(cstr(g.value(2, c))).toLowerCase() === target) return c;
  }
  return 0;
}

const REQUIRED_SOURCE = [
  'Voyager Building ID', 'Building Address', 'Building City', 'Building State', 'Building ZIP', 'Building County',
  'Acquisition or Rehab', 'BIN #', 'Date of Allocation', 'Placed In Service Date', 'First Credit Year',
];

export function buildAffBuilding(books: SourceBook[], ctx?: BuildContext): EtlModuleResult {
  const out = new EtlSheetBuilder(SHEET);
  const issues: ErrorEntry[] = [];
  const log: string[] = [];

  const stop = (file: string, column: string) => {
    // Cells(i, 0) / End(xlUp) on column 0 raises run-time error 1004; ErrHandler shows the message and ends the macro.
    const message = `Error: Application-defined or object-defined error (column "${column}" not found on row 2 of "Building Info"). File: ${file}. Generation stopped.`;
    issues.push({ sheet: SHEET, column, row: 0, message, file });
    log.push(`${file}: ${message}`);
  };

  outer: for (const book of books) {
    const g = book.sheet('Building Info');
    if (!g) {
      log.push(`${book.name}: skipped (sheet "Building Info" not found).`);
      continue;
    }
    const col: Record<string, number> = {};
    for (const h of REQUIRED_SOURCE) col[h] = headerCol(g, h);

    if (col['Voyager Building ID'] === 0) {
      stop(book.name, 'Voyager Building ID');
      break;
    }
    const lastRow = g.lastRowInColumn(col['Voyager Building ID']);
    let added = 0;

    // Tool addition: "Voyager Property ID" on Building Info is =Property Control!B3, so it reads 0 while B3 is blank.
    // The macro would write that 0; here the code is taken from the Property Matrix when it can be matched.
    const ownCode = propertyCodeOf(book);
    let fallback: string | null = null;
    if (ownCode === null) {
      const found = ctx?.lookup?.resolve(book.name, buildingAddresses(book));
      if (found) {
        fallback = found.code;
        log.push(`${book.name}: Property Control!B3 is blank; Property_Code ${found.code} taken from the Property Matrix (matched by ${found.how}).`);
      } else {
        const why = ctx?.lookup ? 'no matching property was found in the Property Matrix' : 'upload the Property Matrix on the Dashboard to look it up by property name';
        const message = `Property_Code is 0/blank for ${book.name}: Property Control!B3 (Voyager Property Code) is blank and ${why}.`;
        issues.push({ sheet: SHEET, column: 'Property_Code', row: 0, message, file: book.name });
        log.push(`${book.name}: ${message}`);
      }
    }

    for (let r = 3; r <= lastRow; r++) {
      if (g.lastColInRow(r) === 0) continue; // CountA(row) = 0

      const missing = REQUIRED_SOURCE.find((h) => col[h] === 0);
      if (missing) {
        stop(book.name, missing);
        break outer;
      }

      // property column: "Voyager Property Code" first, then "Voyager Property ID"
      let pc = headerCol(g, 'Voyager Property Code');
      if (pc === 0) pc = headerCol(g, 'Voyager Property ID');
      let propertyCode = pc > 0 ? vbaTrim(cstr(g.value(r, pc))) : '';
      if (fallback !== null && (propertyCode === '' || propertyCode === '0')) propertyCode = fallback;

      const state = cleanState(vbaTrim(cstr(g.value(r, col['Building State']))));
      const allocText = formatDateText(g.value(r, col['Date of Allocation']), false);
      const placedText = formatDateText(g.value(r, col['Placed In Service Date']), true);
      const firstText = formatDateText(g.value(r, col['First Credit Year']), false);
      const binType = vbaTrim(cstr(g.value(r, col['Acquisition or Rehab'])));
      const binValue = vbaTrim(cstr(g.value(r, col['BIN #'])));

      out.startRow();
      if (binValue !== '' && binValue.toUpperCase() !== 'NA' && binValue.toUpperCase() !== 'N/A') {
        const t = binType.toLowerCase();
        if (t === 'acquisition') out.setString('BIN_Acquisition', binValue);
        else if (t === 'rehab') out.setString('BIN_Rehab', binValue);
      }
      out.setString('Property_Code', propertyCode);
      out.setVariant('Building_Code', g.value(r, col['Voyager Building ID']));
      out.setVariant('Address_Line1', g.value(r, col['Building Address']));
      out.setVariant('City', g.value(r, col['Building City']));
      out.setString('State', state);
      out.setVariant('Zip_Code', g.value(r, col['Building ZIP']));
      out.setVariant('County', g.value(r, col['Building County']));
      out.setString('Placed_In_Service_Date', placedText);
      out.setString('Allocation_Date', allocText);
      out.setString('First_Credit_Year', firstText);
      added++;
    }
    log.push(`${book.name}: ${added} building row(s).`);
  }

  return { tables: [out.build()], issues, log };
}
