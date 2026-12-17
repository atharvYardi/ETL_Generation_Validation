import { CellValue, ErrorEntry, EtlModuleResult } from '../../models/etl.models';
import { EtlSheetBuilder } from '../etl-template';
import { UNASSIGNED } from '../../export/property-groups';
import { BuildContext, buildingAddresses } from '../property-lookup';
import { SheetGrid } from '../sheet-grid';
import { SourceBook } from '../source-book';
import { assignLikeExcel, cstr, vbaTrim } from '../vba-helpers';
import { propertyCodeOf } from './sources-reasons.etl';

/**
 * UnitTypeCharges.Populate_ETL_ResUnitTypeDetails - Compliance Workbook folder (Main_Filter!C13).
 * Every charge of "Unit Type Charges" (Application = -2, Move-In = -1, Move-Out = 0) is repeated for every distinct
 * "Voyager Unit Type" of the same workbook's "AMI & Unit Type Mapping" sheet. The output is then sorted by UnitType_Code.
 */
const SHEET = 'ETL_ResUnitTypeDetails';

type ColKey =
  | 'ChargeCode' | 'ChargeDescription' | 'Amount' | 'Instances' | 'Tax' | 'Recurring' | 'Required' | 'Modify'
  | 'MonthsToStart' | 'Duration' | 'Roommate' | 'Spouse' | 'Guarantor' | 'Other';

type Cell = string | number | boolean | Date | null;

/** `LCase(Trim(cell.Value))` (an error value reads as blank here). */
function lowerTrim(g: SheetGrid, r: number, c: number): string {
  return g.isError(r, c) ? '' : vbaTrim(cstr(g.value(r, c))).toLowerCase();
}

/** UnitTypeCharges.SetUnitTypesFromAMI: distinct (case-sensitive) values of the "Voyager Unit Type" column. */
function unitTypesFromAmi(g: SheetGrid): string[] {
  const lastRow = g.lastRowInColumn(1);
  const lastCol = g.lastColInRow(1);
  let col = 0;
  for (let c = 1; c <= lastCol && col === 0; c++) if (lowerTrim(g, 1, c).includes('voyager unit type')) col = c;
  if (col === 0) return [];
  const seen = new Set<string>();
  for (let r = 2; r <= lastRow; r++) {
    const v = g.isError(r, col) ? '' : vbaTrim(cstr(g.value(r, col)));
    if (v !== '') seen.add(v);
  }
  return [...seen];
}

/** FindChargeSectionHeaders: the LAST row of column A that holds each section title. */
function sectionHeaders(g: SheetGrid): { app: number; moveIn: number; moveOut: number } {
  const res = { app: 0, moveIn: 0, moveOut: 0 };
  const lastRow = g.lastRowInColumn(1);
  for (let i = 1; i <= lastRow; i++) {
    const v = lowerTrim(g, i, 1);
    if (v.includes('application charges')) res.app = i;
    if (v.includes('move-in charges') || v.includes('move in charges')) res.moveIn = i;
    if (v.includes('move-out charges') || v.includes('move out charges')) res.moveOut = i;
  }
  return res;
}

/** BuildColumnMap: the first rule that matches decides the field; a later column with the same field replaces an earlier one. */
function columnMap(g: SheetGrid, headerRow: number): Map<ColKey, number> {
  const map = new Map<ColKey, number>();
  const lastCol = g.lastColInRow(headerRow);
  for (let i = 1; i <= lastCol; i++) {
    const h = lowerTrim(g, headerRow, i);
    const has = (t: string) => h.includes(t);
    if (has('charge code')) map.set('ChargeCode', i);
    else if (has('charge description')) map.set('ChargeDescription', i);
    else if (has('amount')) map.set('Amount', i);
    else if (has('instances')) map.set('Instances', i);
    else if (has('tax')) map.set('Tax', i);
    else if (has('rec')) map.set('Recurring', i);
    else if (has('req')) map.set('Required', i);
    else if (has('mod')) map.set('Modify', i);
    else if (has('months to start')) map.set('MonthsToStart', i);
    else if (has('duration')) map.set('Duration', i);
    else if (has('roommate')) map.set('Roommate', i);
    else if (has('spouse')) map.set('Spouse', i);
    else if (has('guarantor')) map.set('Guarantor', i);
    else if (has('other')) map.set('Other', i);
  }
  return map;
}

/** NextSectionRow: the nearest following section title, else the row after the last used row of column A. */
function nextSectionRow(current: number, next1: number, next2: number, g: SheetGrid): number {
  let min = g.lastRowInColumn(1) + 1;
  for (const r of [next1, next2]) if (r > current && r < min) min = r;
  return min;
}

/** UnitTypeCharges.IsNonEmpty */
const isNonEmpty = (v: Cell): boolean => v !== null && vbaTrim(cstr(v)) !== '';

function writeChargeRows(
  g: SheetGrid, map: Map<ColKey, number>, startRow: number, endRow: number, chargeType: number, unitTypes: string[], out: EtlSheetBuilder, owner: string,
): number {
  let written = 0;
  const read = (key: ColKey, r: number): Cell => {
    const c = map.get(key);
    if (!c || g.isError(r, c)) return key === 'ChargeCode' || key === 'ChargeDescription' ? '' : null;
    return g.value(r, c);
  };

  for (let rw = startRow; rw <= endRow - 1; rw++) {
    const code = read('ChargeCode', rw);
    const desc = read('ChargeDescription', rw);
    const amount = read('Amount', rw);
    const instances = read('Instances', rw);
    // Stop at the first row where both Charge Code and Charge Description are blank
    if (vbaTrim(cstr(code)) === '' && vbaTrim(cstr(desc)) === '') break;

    const flag = (key: ColKey, header: string) => {
      if (isNonEmpty(read(key, rw))) out.setRaw(header, -1);
    };
    for (const unitType of unitTypes) {
      out.startRow(owner);
      out.setString('UnitType_Code', unitType);
      out.setRaw('ChargeType', chargeType);
      out.setVariant('ChargeCode', code);
      out.setVariant('Amount', amount);
      out.setVariant('Instances', instances);
      flag('Tax', 'Tax');
      flag('Recurring', 'Recurring');
      flag('Required', 'Required');
      flag('Modify', 'Modify');
      if (chargeType === -1) {
        // Months_to_Start and Duration only exist for Move-In charges
        out.setVariant('Months_to_Start', read('MonthsToStart', rw));
        out.setVariant('Duration', read('Duration', rw));
      }
      flag('Roommate', 'IsRoommate');
      flag('Spouse', 'IsSpouse');
      flag('Guarantor', 'IsGuarantor');
      flag('Other', 'IsOther');
      written++;
    }
  }
  return written;
}

/** Excel sort ascending on one column: numbers first, then text (case-insensitive, punctuation ignored), blanks last. Stable. */
function compareCells(a: CellValue, b: CellValue): number {
  const blank = (v: CellValue) => v === null || v === '';
  if (blank(a) || blank(b)) return blank(a) === blank(b) ? 0 : blank(a) ? 1 : -1;
  const na = typeof a === 'number';
  const nb = typeof b === 'number';
  if (na && nb) return (a as number) - (b as number);
  if (na !== nb) return na ? -1 : 1;
  return cstr(a).localeCompare(cstr(b), undefined, { sensitivity: 'base', ignorePunctuation: true });
}

export function buildUnitTypeCharges(books: SourceBook[], ctx?: BuildContext): EtlModuleResult {
  const out = new EtlSheetBuilder(SHEET);
  const issues: ErrorEntry[] = [];
  const log: string[] = [];

  if (books.length === 0) log.push('No Excel files found in the Compliance Workbook folder.');

  for (const book of books) {
    const charges = book.sheet('Unit Type Charges');
    const ami = book.sheet('AMI & Unit Type Mapping');
    if (!charges || !ami) {
      log.push(`${book.name}: skipped (missing expected sheets "Unit Type Charges" and/or "AMI & Unit Type Mapping").`);
      continue;
    }
    const unitTypes = unitTypesFromAmi(ami);
    if (unitTypes.length === 0) {
      log.push(`${book.name}: skipped (no unit types found in "AMI & Unit Type Mapping").`);
      continue;
    }

    // Tool addition: the sheet has no Property_Code column, so each row remembers its workbook's property for the
    // per-property download folders (B3, else the Property Matrix lookup, else "_Unassigned").
    const owner = propertyCodeOf(book) ?? ctx?.lookup?.resolve(book.name, buildingAddresses(book))?.code ?? UNASSIGNED;
    if (owner === UNASSIGNED) log.push(`${book.name}: property code unknown (Property Control!B3 blank, no Property Matrix match); its rows are filed under "${UNASSIGNED}" in the downloads.`);

    const h = sectionHeaders(charges);
    let added = 0;
    if (h.app > 0) {
      added += writeChargeRows(charges, columnMap(charges, h.app + 1), h.app + 2, nextSectionRow(h.app, h.moveIn, h.moveOut, charges), -2, unitTypes, out, owner);
    }
    if (h.moveIn > 0) {
      added += writeChargeRows(charges, columnMap(charges, h.moveIn + 1), h.moveIn + 2, nextSectionRow(h.moveIn, h.moveOut, 0, charges), -1, unitTypes, out, owner);
    }
    if (h.moveOut > 0) {
      added += writeChargeRows(charges, columnMap(charges, h.moveOut + 1), h.moveOut + 2, charges.lastRowInColumn(1) + 1, 0, unitTypes, out, owner);
    }
    log.push(`${book.name}: ${added} charge row(s) for ${unitTypes.length} unit type(s).`);
  }

  // Column C cleanup: a blank (spaces only) ChargeCode is cleared, others are trimmed and re-typed like the macro's rewrite.
  const ci = out.col('ChargeCode');
  for (const row of out.rows) {
    const v = row[ci];
    if (typeof v === 'string') row[ci] = vbaTrim(v) === '' ? null : assignLikeExcel(vbaTrim(v), false);
  }

  // Sort by UnitType_Code (A3:R...), ascending, not case sensitive, no header.
  const ai = out.col('UnitType_Code');
  const sorted = out.rows
    .map((row, index) => ({ row, index, owner: out.owners[index] }))
    .sort((x, y) => compareCells(x.row[ai], y.row[ai]) || x.index - y.index);
  out.rows.splice(0, out.rows.length, ...sorted.map((x) => x.row));
  out.owners.splice(0, out.owners.length, ...sorted.map((x) => x.owner));

  return { tables: [out.build()], issues, log };
}
