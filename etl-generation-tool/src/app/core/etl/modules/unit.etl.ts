import { ErrorEntry, EtlModuleResult } from '../../models/etl.models';
import { EtlSheetBuilder } from '../etl-template';
import { BuildContext } from '../property-lookup';
import { SheetGrid } from '../sheet-grid';
import { SourceBook } from '../source-book';
import { cleanTrim, cstr, findHeaderColumn, vbaIsNumeric, vbaTrim } from '../vba-helpers';
import { cleanState } from './building.etl';
import { US_STATES } from './property.etl';
import { propertyCodeFallback } from './sources-reasons.etl';

/**
 * Unit.Generate_ETL_CommUnit_Sheet - Compliance Workbook folder (Main_Filter!C13): "AMI & Unit Type Mapping" rows
 * (address, rent, SQFT, beds, unit type) combined with the "Building Info" sheet (city, state, ZIP, street) -> ETL_CommUnits.
 * AffUnits (Sheet18.Generate_ETL_AffUnits_Sheet, Unit Directory report) is a separate source and is not part of this builder.
 */
const SHEET = 'ETL_CommUnits';

/** The 51 name -> abbreviation pairs of the macro's stateMap, in the macro's order (the first name found in the text wins). */
const STATE_NAMES: [string, string][] = (() => {
  const all = Object.entries(US_STATES);
  const end = all.findIndex(([name]) => name === 'District of Columbia');
  return all.slice(0, end + 1).map(([name, abbr]) => [name.toLowerCase(), abbr] as [string, string]);
})();

/** Unit.CleanUnitCode */
export function cleanUnitCode(code: string): string {
  let u = code.replace(/\s+/g, '-').replace(/[^A-Za-z0-9-]/g, '').replace(/-+/g, '-');
  while (u.startsWith('-')) u = u.slice(1);
  while (u.endsWith('-')) u = u.slice(0, -1);
  return u;
}

/** Unit.GetNumericPart: digits, comma, dot and minus kept; "" when there is no number. */
export function getNumericPart(v: string | number | boolean | Date | null): number | '' {
  if (v === null) return '';
  let s = vbaTrim(cstr(v));
  if (s === '') return '';
  s = s.replace(/[$£€¥\u00A0 ]/g, '').replace(/[^0-9.,-]/g, '').replace(/,/g, '');
  return vbaIsNumeric(s) ? Number(s) : '';
}

/** Unit.FindHeaderColumnContains: first cell (row by row, rows 1-20) whose cleaned text contains the keyword. */
function findHeaderColumnContains(g: SheetGrid, keyword: string, rowStart = 1, rowEnd = 20): number {
  let maxLastCol = 1;
  for (let r = rowStart; r <= rowEnd; r++) maxLastCol = Math.max(maxLastCol, g.lastColInRow(r));
  const key = cleanTrim(keyword).toLowerCase();
  for (let r = rowStart; r <= rowEnd; r++) {
    for (let c = 1; c <= maxLastCol; c++) {
      if (g.isError(r, c)) continue;
      const text = cleanTrim(cstr(g.value(r, c)).replace(/\r/g, '').replace(/\n/g, '')).toLowerCase();
      if (text.includes(key)) return c;
    }
  }
  return 0;
}

/** Building.GetBuildingCode: Trim(cell.Text), else Trim(CStr(cell.Value)). */
function buildingCode(g: SheetGrid, r: number, c: number): string {
  const t = vbaTrim(g.text(r, c));
  if (t !== '') return t;
  return g.isError(r, c) ? '' : vbaTrim(cstr(g.value(r, c)));
}

/** Address_1 from the unit address text (city-based first, then the unit-label fallback). */
export function extractAddress1(rawIn: string, unitCode: string, city: string): string {
  let raw = rawIn.replace(/\t/g, ' ').replace(/\u00A0/g, ' ').replace(/\s+/g, ' ');
  raw = vbaTrim(raw);

  // ". " -> ", " when the text has no comma and a capital letter follows
  if (!raw.includes(',')) {
    const p = raw.indexOf('. ');
    if (p >= 0 && /[A-Z]/.test(raw.charAt(p + 2))) raw = raw.slice(0, p + 1) + ', ' + raw.slice(p + 2);
  }

  // STEP 1: everything before the building's city
  let finalAddress = '';
  let cityName = city.replace(/\t/g, ' ').replace(/\u00A0/g, ' ');
  cityName = vbaTrim(cityName.replace(/\s+/g, ' '));
  if (cityName !== '') {
    try {
      const pattern = `\\b${cityName.replace(/\(/g, '\\(').replace(/\)/g, '\\)')}\\b`.replace(/ /g, '\\s+');
      const m = new RegExp(pattern, 'i').exec(raw);
      if (m && m.index > 0) {
        finalAddress = vbaTrim(raw.slice(0, m.index));
        if (finalAddress.endsWith(',')) finalAddress = vbaTrim(finalAddress.slice(0, -1));
      }
    } catch {
      /* a city name that is not a valid pattern simply does not match */
    }
  }
  if (finalAddress !== '') return finalAddress;

  // STEP 2: fallback
  if (raw === '') return '';
  const baseAddress = vbaTrim(raw.split(',')[0]);
  const unitTail = unitCode.includes('-') ? unitCode.split('-').pop()! : unitCode;
  let lastMatchEnd = 0;
  for (const m of baseAddress.matchAll(/\b(?:Apt|Apartment|Unit|#|Ste|Suite|Lot|Bldg)\s*[A-Za-z0-9-]+/gi)) lastMatchEnd = m.index! + m[0].length;
  for (const m of baseAddress.matchAll(new RegExp(`(^|[^\\w])${unitTail}([^\\w]|$)`, 'gi'))) {
    if (m.index! > 1) lastMatchEnd = Math.max(lastMatchEnd, m.index! + m[0].length);
  }
  return lastMatchEnd > 0 ? vbaTrim(baseAddress.slice(0, lastMatchEnd)) : baseAddress;
}

interface BuildingRow {
  street: string;
  city: string;
  state: string;
  zip: string;
}

export function buildCommUnits(books: SourceBook[], ctx?: BuildContext): EtlModuleResult {
  const out = new EtlSheetBuilder(SHEET);
  const issues: ErrorEntry[] = [];
  const log: string[] = [];
  const stop = (file: string, column: string, detail: string) => {
    // Cells(i, 0) raises run-time error 1004; the macro's ErrHandler shows the message and ends the run.
    const message = `Error: Application-defined or object-defined error (${detail}). File: ${file}. Generation stopped.`;
    issues.push({ sheet: SHEET, column, row: 0, message, file });
    log.push(`${file}: ${message}`);
  };

  if (books.length === 0) log.push('No Excel files found in the Compliance Workbook folder.');

  for (const book of books) {
    const src = book.sheet('AMI & Unit Type Mapping');
    const bldg = book.sheet('Building Info');
    if (!src || !bldg) {
      log.push(`${book.name}: skipped (missing required sheets "AMI & Unit Type Mapping" and/or "Building Info").`);
      continue;
    }

    // ---- Building Info dictionary (first row of each Voyager Building ID wins) ----
    const cBldgId = findHeaderColumn(bldg, 'Voyager Building ID', 2);
    const cBAddr = findHeaderColumn(bldg, 'Building Address', 2);
    const cBCity = findHeaderColumn(bldg, 'Building City', 2);
    const cBState = findHeaderColumn(bldg, 'Building State', 2);
    const cBZip = findHeaderColumn(bldg, 'Building ZIP', 2);
    const missingB = (
      [['Voyager Building ID', cBldgId], ['Building Address', cBAddr], ['Building City', cBCity], ['Building State', cBState], ['Building ZIP', cBZip]] as [string, number][]
    ).find(([, c]) => c === 0);
    if (missingB) {
      stop(book.name, missingB[0], `column "${missingB[0]}" not found on "Building Info"`);
      break;
    }
    const bldgDict = new Map<string, BuildingRow>();
    const text = (g: SheetGrid, r: number, c: number) => (g.isError(r, c) ? '' : vbaTrim(cstr(g.value(r, c))));
    const lastBldgRow = bldg.lastRowInColumn(cBldgId);
    for (let i = 2; i <= lastBldgRow; i++) {
      if (bldg.isEmpty(i, cBldgId)) continue;
      const id = buildingCode(bldg, i, cBldgId);
      if (bldgDict.has(id)) continue;
      bldgDict.set(id, {
        street: text(bldg, i, cBAddr),
        city: text(bldg, i, cBCity),
        state: cleanState(text(bldg, i, cBState)),
        zip: text(bldg, i, cBZip),
      });
    }

    // ---- columns of "AMI & Unit Type Mapping" ----
    const cols = {
      'Property Code': findHeaderColumn(src, 'Property Code'),
      'Voyager Building ID': findHeaderColumn(src, 'Voyager Building ID'),
      'Unit Code': findHeaderColumn(src, 'Unit Code'),
      'Unit Address with City, State, and ZIP': findHeaderColumnContains(src, 'Unit Address with City, State, and ZIP'),
      'Bedroom Size': findHeaderColumn(src, 'Bedroom Size'),
      'Unit Square Footage': findHeaderColumn(src, 'Unit Square Footage'),
      'Voyager Unit Type': findHeaderColumnContains(src, 'Voyager Unit Type'),
      'Market Unit Rent': findHeaderColumn(src, 'Market Unit Rent'),
    };
    const missingS = Object.entries(cols).find(([, c]) => c === 0);
    if (missingS) {
      stop(book.name, missingS[0], `column "${missingS[0]}" not found on "AMI & Unit Type Mapping"`);
      break;
    }
    const cProp = cols['Property Code'];
    const cBldg = cols['Voyager Building ID'];
    const cUnit = cols['Unit Code'];
    const cAddress = cols['Unit Address with City, State, and ZIP'];
    const cBeds = cols['Bedroom Size'];
    const cSqft = cols['Unit Square Footage'];
    const cUt = cols['Voyager Unit Type'];
    const cRent = cols['Market Unit Rent'];

    // Tool addition: this sheet's "Property Code" is =Property Control!B3 (0 while B3 is blank). See propertyCodeFallback.
    let fallback: string | null | undefined;
    const fallbackCode = () => (fallback === undefined ? (fallback = propertyCodeFallback(book, ctx, SHEET, log, issues)) : fallback);

    const lastRow = src.lastRowInColumn(1);
    let added = 0;
    for (let i = 2; i <= lastRow; i++) {
      // Stop when Unit Code is blank
      if (text(src, i, cUnit) === '') break;

      let propertyCode = text(src, i, cProp);
      if (propertyCode === '' || propertyCode === '0') propertyCode = fallbackCode() ?? propertyCode;
      const bldgID = buildingCode(src, i, cBldg);
      const unitCode = cleanUnitCode(text(src, i, cUnit));
      const b = bldgDict.get(bldgID);

      // ---- Address_1 ----
      const rawAddress = text(src, i, cAddress);
      let finalAddress: string;
      if (rawAddress === '') {
        const cleanUnit = vbaTrim(unitCode.replace(/ /g, ''));
        finalAddress = b && b.street !== '' ? `${b.street} #${cleanUnit}` : `#${cleanUnit}`;
      } else {
        finalAddress = extractAddress1(rawAddress, unitCode, b?.city ?? '');
      }

      // ---- State: Building Info first, else searched in the text of column <Building Address column> of this sheet ----
      // (the macro reuses the Building Info column number "colAddr" here; that is reproduced as it is)
      const addrText = text(src, i, cBAddr);
      let state = '';
      if (b && b.state !== '') state = b.state;
      else if (addrText !== '') {
        const lower = addrText.toLowerCase();
        const byName = STATE_NAMES.find(([name]) => lower.includes(name));
        if (byName) state = byName[1];
        else {
          for (const word of addrText.split(' ')) {
            if (word.length !== 2) continue;
            const hit = STATE_NAMES.find(([, abbr]) => abbr === word.toUpperCase());
            if (hit) {
              state = hit[1];
              break;
            }
          }
        }
      }
      if (state !== '') state = cleanState(state);

      // ---- ZIP: Building Info first, else the last five digits of the same text ----
      let zip = b && b.zip !== '' ? b.zip : '';
      if (zip === '' && addrText.length >= 5) {
        const last5 = addrText.slice(-5);
        if (vbaIsNumeric(last5)) zip = last5;
      }

      out.startRow();
      out.setString('Property_Code', propertyCode);
      out.setString('Unit_Code', unitCode);
      out.setString('Address_1', finalAddress);
      out.setString('Bldg_Code', bldgID);
      out.setVariant('Rent', getNumericPart(src.isError(i, cRent) ? null : src.value(i, cRent)));
      out.setVariant('SQFT', getNumericPart(src.isError(i, cSqft) ? null : src.value(i, cSqft)));
      out.setVariant('BedRooms', getNumericPart(src.isError(i, cBeds) ? null : src.value(i, cBeds)));
      out.setString('Rental_Type', 'Residential');
      out.setVariant('Unit_Type', src.isError(i, cUt) ? null : src.value(i, cUt));
      out.setString('City', b?.city ?? '');
      out.setString('State', state);
      out.setString('Zip_Code', zip);
      out.setString('Country', 'US');
      added++;
    }
    log.push(`${book.name}: ${added} unit row(s).`);
  }

  return { tables: [out.build()], issues, log };
}
