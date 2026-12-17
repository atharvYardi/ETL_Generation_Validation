import { ErrorEntry, EtlModuleResult } from '../../models/etl.models';
import { EtlSheetBuilder } from '../etl-template';
import { BuildContext } from '../property-lookup';
import { SourceBook } from '../source-book';
import { cstr, headerLower, vbaCLng, vbaFormat2, vbaIsNumeric, vbaTrim, vbaVal } from '../vba-helpers';
import { propertyCodeFor } from './sources-reasons.etl';

/**
 * UnitType.Populate_ETL_ResUnitTypes - Compliance Workbook folder (Main_Filter!C13), sheet "AMI & Unit Type Mapping"
 * -> ETL_ResUnitTypes. One row per distinct "Voyager Unit Type" of each workbook. The property name (Property Matrix,
 * Main_Filter!C8) is used only to build a description when the sheet has none.
 */
const SHEET = 'ETL_ResUnitTypes';

/** Wanted columns: first header (row 1) that CONTAINS the text, like `InStr(headerValue, "...") > 0 And col = 0`. */
const WANTED: [key: 'unit' | 'desc' | 'beds' | 'baths' | 'sqft' | 'rent', text: string][] = [
  ['unit', 'voyager unit type'],
  ['desc', 'description'],
  ['beds', 'bedroom size'],
  ['baths', 'bathroom size'],
  ['sqft', 'square footage'],
  ['rent', 'market unit rent'],
];

interface Group {
  desc: string;
  beds: string | number | boolean | Date | null;
  baths: string | number | boolean | Date | null;
  sqft: Set<string>;
  rent: Set<string>;
}

/**
 * The number of a Bedroom Size cell: a number stays as it is; text keeps only its first number ("3 Br" -> 3, "2 Bed / 1 Bath" -> 2,
 * "1.5 BR" -> 1.5). Text without a number ("Studio") gives null.
 */
export function numberInBeds(v: string | number | boolean | Date | null): number | null {
  if (typeof v === 'number') return v;
  if (v === null || typeof v === 'boolean' || v instanceof Date) return null;
  const m = /\d+(?:\.\d+)?/.exec(String(v).replace(/,/g, ''));
  return m ? Number(m[0]) : null;
}

export function buildUnitTypes(books: SourceBook[], ctx?: BuildContext): EtlModuleResult {
  const out = new EtlSheetBuilder(SHEET);
  const issues: ErrorEntry[] = [];
  const log: string[] = [];
  const skip = (book: string, column: string, message: string) => {
    issues.push({ sheet: SHEET, column, row: 0, message, file: book });
    log.push(`${book}: skipped (${message})`);
  };

  if (books.length === 0) log.push('No Excel files found in the Compliance Workbook folder.');

  for (const book of books) {
    // --- property code ("Property Control"!B3) ---
    if (!book.sheet('Property Control')) {
      skip(book.name, 'Property_Code', `'Property Control' sheet not found in workbook: ${book.name}`);
      continue;
    }
    const propertyCode = propertyCodeFor(book, ctx, SHEET, log, issues);
    if (propertyCode === null) continue;
    const propertyName = ctx?.lookup?.nameOf(propertyCode) ?? '';

    const g = book.sheet('AMI & Unit Type Mapping');
    if (!g) {
      skip(book.name, 'UnitType_Code', `Sheet "AMI & Unit Type Mapping" not found in workbook: ${book.name}`);
      continue;
    }

    const lastRow = g.lastRowInColumn(1);
    const lastCol = g.lastColInRow(1);
    const col: Record<string, number> = { unit: 0, desc: 0, beds: 0, baths: 0, sqft: 0, rent: 0 };
    for (let c = 1; c <= lastCol; c++) {
      const h = g.isError(1, c) ? '' : headerLower(cstr(g.value(1, c)));
      for (const [key, text] of WANTED) if (h.includes(text) && col[key] === 0) col[key] = c;
    }
    if (Object.values(col).some((c) => c === 0)) {
      skip(book.name, 'Columns', `One or more required columns not found in 'AMI & Unit Type Mapping' in workbook: ${book.name}`);
      continue;
    }
    if (lastRow < 2) {
      skip(book.name, 'UnitType_Code', `No data found in 'AMI & Unit Type Mapping' of workbook: ${book.name}`);
      continue;
    }

    // --- one entry per unit type (the first row supplies description, beds and baths) ---
    const dict = new Map<string, Group>();
    for (let r = 2; r <= lastRow; r++) {
      const code = g.isError(r, col['unit']) ? '' : vbaTrim(cstr(g.value(r, col['unit'])));
      if (code === '') continue;

      let rent = vbaTrim(g.isError(r, col['rent']) ? '' : cstr(g.value(r, col['rent']))).replace(/\$/g, '').replace(/,/g, '').replace(/ /g, '');
      if (!vbaIsNumeric(rent)) rent = '0';
      let sqft = (g.isError(r, col['sqft']) ? '' : vbaTrim(cstr(g.value(r, col['sqft'])))).replace(/,/g, '').replace(/ /g, '');
      if (!vbaIsNumeric(sqft)) sqft = '0';

      const group = dict.get(code);
      if (!group) {
        dict.set(code, {
          desc: g.isError(r, col['desc']) ? '' : cstr(g.value(r, col['desc'])),
          beds: g.value(r, col['beds']),
          baths: g.value(r, col['baths']),
          sqft: new Set([sqft]),
          rent: new Set([rent]),
        });
      } else {
        group.rent.add(rent);
        group.sqft.add(sqft);
      }
    }

    // --- write ---
    let added = 0;
    for (const [code, item] of dict) {
      out.startRow();
      out.setString('UnitType_Code', code);
      out.setString('Property_Code', propertyCode);
      // Bedroom Size with text ("3 Br", "2 Bedroom") -> only the number (3, 2); no number in it -> left empty
      const bedsNumber = numberInBeds(item.beds);
      out.setVariant('Beds', bedsNumber);

      const beds = bedsNumber === null ? '' : String(bedsNumber);
      const baths = vbaTrim(cstr(item.baths));
      let desc = vbaTrim(item.desc);
      if (desc === '') {
        desc = propertyName.length > 29 ? `${propertyName} ${beds}B ${baths}B` : `${propertyName} ${beds}Bed ${baths}Bath`;
      }
      out.setString('Description', desc);
      out.setVariant('Baths', item.baths);

      // Several different SQFT / rent values for the same unit type -> 0
      if (item.sqft.size > 1) out.setRaw('SQFT', 0);
      else {
        const key = [...item.sqft][0];
        out.setRaw('SQFT', vbaVal(key) !== 0 ? vbaCLng(Number(key.replace(/[dD]/, 'e'))) : 0);
      }
      if (item.rent.size > 1) out.setRaw('Rent', 0);
      else {
        const key = [...item.rent][0];
        if (vbaVal(key) !== 0) out.setString('Rent', vbaFormat2(vbaVal(key)));
        else out.setRaw('Rent', 0);
      }
      added++;
    }
    log.push(`${book.name}: ${added} unit type(s) for ${propertyCode}.`);
  }

  return { tables: [out.build()], issues, log };
}
