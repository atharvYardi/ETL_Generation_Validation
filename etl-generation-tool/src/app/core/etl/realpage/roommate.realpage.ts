import { ErrorEntry, EtlModuleResult } from '../../models/etl.models';
import { EtlSheetBuilder } from '../etl-template';
import { resolveReportProperty } from '../modules/report-property';
import { BuildContext } from '../property-lookup';
import { SheetGrid } from '../sheet-grid';
import { SourceBook } from '../source-book';
import { vbaTrim } from '../vba-helpers';
import { findPartRow, smartExactColumn, smartPartialColumn } from './realpage-headers';
import { REALPAGE_MAPPING_SETS } from './realpage-mapping';
import { realPageTemplate } from './realpage-templates';
import { MappingPair, formatPhoneUS, stripToAlphanumeric, unitWithoutBuilding } from './realpage-utils';

/**
 * RealPage Roommate.bas: Pull_ResRoommates_Full_WithNames (Contact Level Contact Report -> ETL_ResRoommates).
 *
 * Differences to the MRI BostonPost macro: only "Current resident" rows (Lease-level Occupancy Status) are used, the head of household
 * is recognised by an exact Relationship value, phones are formatted "(XXX) XXX-XXXX" into the four phone columns that have a source
 * column, Roommate_Occupant / Occupant_Type come from the Relationship text (not from a date of birth) and the HOH of a roommate is
 * the head-of-household row with the same Unit, Move-in and Household Name.
 */

const SHEET = 'ETL_ResRoommates';
const MOVE_IN_HEADERS = ['Move-in Date', 'Move-in', 'Move in', 'Move In Date', 'MoveIn'];
const RELATION_HEADERS = ['Relationship (Household Status)', 'Relationship', 'Relationship to HOH', 'Rel'];
const OCCUPANCY_HEADERS = ['Lease-level Occupancy Status', 'Lease-level Occupancy', 'Occupancy Status', 'Lease Occupancy Status'];
const UNIT_FALLBACKS = ['Unit#', 'Unit #', 'Apt#', 'Unit'];

/** Header names the roommate macro reads from Resident_Filter (N14, P14, Q14, S12, S18, S19:S22). */
export interface RoommateHeaders {
  unit: string;
  first: string;
  last: string;
  ssn: string;
  email: string;
  phones: [string, string, string, string];
  /** From "Roommate columns" (Source to Voyager Mapping); blank = the standard header names. */
  moveIn: string;
  relation: string;
  household: string;
  occupancy: string;
  /** Every source column entered in "Roommate columns" (used to find the header row of reports with other names). */
  mappedSources: string[];
}

/** Resident_Filter!S:T lookup by target column (the macro reads the fixed cells next to the target name). */
export function sourceOfTarget(rows: MappingPair[], target: string): string {
  const hit = rows.find((r) => vbaTrim(r.target).toLowerCase() === target.toLowerCase() && vbaTrim(r.source) !== '');
  return hit ? vbaTrim(hit.source) : '';
}

export function roommateHeaders(ctx?: BuildContext): RoommateHeaders {
  const cols = ctx?.options?.mappings?.['resident-columns'] ?? REALPAGE_MAPPING_SETS.find((s) => s.id === 'resident-columns')!.defaults;
  const keys = ctx?.options?.mappings?.['resident-keys'] ?? REALPAGE_MAPPING_SETS.find((s) => s.id === 'resident-keys')!.defaults;
  // "Roommate columns": a source entered there wins; a blank one keeps the behaviour above
  const own = ctx?.options?.mappings?.['roommate-columns'] ?? [];
  const pick = (target: string, standard: string): string => sourceOfTarget(own, target) || standard;
  return {
    unit: pick('Unit_Code', vbaTrim(keys[0]?.target ?? '')),
    first: pick('Roommate_FirstName', vbaTrim(keys[1]?.target ?? '')),
    last: pick('Roommate_LastName', vbaTrim(keys[2]?.target ?? '')),
    ssn: pick('Roommate_SSN', sourceOfTarget(cols, 'Social_Security_Number')),
    email: pick('Roommate_Email', sourceOfTarget(cols, 'Email')),
    phones: [
      pick('Roommate_PhoneNumber1', sourceOfTarget(cols, 'Phone_Number_1')),
      pick('Roommate_PhoneNumber2', sourceOfTarget(cols, 'Phone_Number_2')),
      pick('Roommate_PhoneNumber3', sourceOfTarget(cols, 'Phone_Number_3')),
      pick('Roommate_PhoneNumber4', sourceOfTarget(cols, 'Phone_Number_4')),
    ],
    moveIn: sourceOfTarget(own, 'Roommate_MoveIn'),
    relation: sourceOfTarget(own, 'Relationship'),
    household: sourceOfTarget(own, 'Household Name'),
    occupancy: sourceOfTarget(own, 'Occupancy Status'),
    mappedSources: own.map((r) => vbaTrim(r.source)).filter((s) => s !== ''),
  };
}

/**
 * First and Last Name mapped to the SAME report column: the column holds the whole name.
 * "Last, First" -> the text before the comma is the last name and the text after it is the first name.
 * No comma: "First ... Last" (the last word is the last name, the rest the first name); a single word is the last name.
 */
export function splitCombinedName(raw: string): { first: string; last: string } {
  const name = vbaTrim(raw);
  if (name === '') return { first: '', last: '' };
  const comma = name.indexOf(',');
  if (comma >= 0) return { last: vbaTrim(name.slice(0, comma)), first: vbaTrim(name.slice(comma + 1)) };
  const parts = name.split(/\s+/);
  if (parts.length < 2) return { first: '', last: name };
  return { first: vbaTrim(parts.slice(0, -1).join(' ')), last: parts[parts.length - 1] };
}

const isHohValue = (rel: string): boolean => rel === 'head of household' || rel === 'hoh' || rel === 'head';

/** The row that holds most of the mapped source headers (only used when the standard header names are not in the report). */
function headerRowFromMapped(g: SheetGrid, sources: string[]): number {
  const counts = new Map<number, number>();
  for (const s of sources) {
    const r = findPartRow(g, s);
    if (r > 0) counts.set(r, (counts.get(r) ?? 0) + 1);
  }
  let best = 0;
  let max = 0;
  for (const [r, n] of counts) {
    if (n > max) {
      max = n;
      best = r;
    }
  }
  return best;
}

/** A column named in "Roommate columns": exact header first, then a header that contains the name; 0 when none. */
function mappedColumn(g: SheetGrid, name: string, rowStart: number, rowEnd: number): number {
  if (name === '') return 0;
  const c = smartExactColumn(g, name, rowStart, rowEnd);
  return c > 0 ? c : smartPartialColumn(g, name, rowStart, rowEnd);
}

/** First header of the list found by the exact lookup. */
function firstExact(g: SheetGrid, names: string[], rowStart: number, rowEnd: number): number {
  for (const n of names) {
    const c = smartExactColumn(g, n, rowStart, rowEnd);
    if (c > 0) return c;
  }
  return 0;
}

export function buildRoommatesRealPage(books: SourceBook[], ctx?: BuildContext): EtlModuleResult {
  const out = new EtlSheetBuilder(SHEET, realPageTemplate(SHEET));
  const log: string[] = [];
  const issues: ErrorEntry[] = [];
  const result = (): EtlModuleResult => ({ tables: [out.build()], issues, log });
  const fail = (column: string, message: string, file: string) => {
    issues.push({ sheet: SHEET, column, row: 0, message, file });
    log.push(`${file}: skipped (${message})`);
  };
  const wanted = roommateHeaders(ctx);
  const sequence = new Map<string, number>(); // Ext_Ref_Roommate_Id counter per property

  const reports = books.filter((b) => b.role === 'active');
  if (reports.length === 0) log.push('No All Active Resident (Contact Level Contact) report provided.');

  for (const book of reports) {
    const prop = resolveReportProperty(book.name, ctx, reports.length, SHEET, log, issues);
    if (prop === null) continue;
    const g = book.firstSheet();
    if (!g) {
      log.push(`${book.name}: skipped (no sheet).`);
      continue;
    }

    // true header row
    let headerRow = findPartRow(g, 'Household Member Name');
    if (headerRow === 0) headerRow = findPartRow(g, 'Relationship');
    // reports with other column names: the header row is the one that holds the columns entered in "Roommate columns"
    if (headerRow === 0) headerRow = headerRowFromMapped(g, wanted.mappedSources);
    if (headerRow === 0) {
      fail(
        'Roommate_LastName',
        "Cannot find header row in source (looked for 'Household Member Name' or 'Relationship'). Enter the report's column names in Source to Voyager Mapping > Roommate columns.",
        book.name,
      );
      continue;
    }
    const lo = headerRow - 5;
    const hi = headerRow + 5;

    // Unit column: mapped name (default Apt#), then the usual names
    const unitHeader = wanted.unit === '' ? 'Apt#' : wanted.unit;
    let unitCol = smartExactColumn(g, unitHeader, lo, hi);
    for (const n of UNIT_FALLBACKS) if (unitCol === 0) unitCol = smartExactColumn(g, n, lo, hi);
    if (unitCol === 0) {
      fail('Unit_Code', 'Failed: Could not find Unit column (mapped Unit header or Unit#/Apt#/Unit).', book.name);
      continue;
    }
    const firstCol = wanted.first !== '' ? smartExactColumn(g, wanted.first, lo, hi) : 0;
    const lastCol = wanted.last !== '' ? smartExactColumn(g, wanted.last, lo, hi) : 0;
    const emailCol = wanted.email !== '' ? smartExactColumn(g, wanted.email, lo, hi) : 0;
    let moveInCol = mappedColumn(g, wanted.moveIn, lo, hi);
    if (moveInCol === 0) moveInCol = firstExact(g, MOVE_IN_HEADERS, lo, hi);
    let relationCol = mappedColumn(g, wanted.relation, lo, hi);
    if (relationCol === 0) relationCol = firstExact(g, RELATION_HEADERS, lo, hi);

    const wide = Math.max(headerRow + 20, 25);
    let householdCol = mappedColumn(g, wanted.household, 1, wide);
    if (householdCol === 0) householdCol = smartExactColumn(g, 'Household Name', 1, wide);
    if (householdCol === 0) householdCol = smartPartialColumn(g, 'Household Name', 1, wide);

    let occupancyCol = mappedColumn(g, wanted.occupancy, 1, wide);
    if (occupancyCol === 0) occupancyCol = firstExact(g, OCCUPANCY_HEADERS, 1, wide);
    if (occupancyCol === 0) occupancyCol = smartPartialColumn(g, 'Lease-level Occupancy Status', 1, wide);
    if (occupancyCol === 0) occupancyCol = smartPartialColumn(g, 'Occupancy Status', 1, wide);
    if (occupancyCol === 0) log.push(`${book.name}: could not find the 'Lease-level Occupancy Status' column. The Current resident filter is not applied.`);

    if (relationCol === 0) log.push(`${book.name}: no Relationship column found, so heads of household cannot be told apart. Map 'Relationship' in Source to Voyager Mapping > Roommate columns.`);

    const phoneCols = wanted.phones.map((h) => (h !== '' ? smartExactColumn(g, h, lo, hi) : 0));
    const ssnCol = wanted.ssn !== '' ? smartExactColumn(g, wanted.ssn, lo, hi) : 0;

    const lastRow = g.lastRowInColumn(unitCol);
    const text = (r: number, c: number): string => vbaTrim(g.text(r, c));
    // First and Last Name mapped to the same column: split the full name ("Last, First") instead of copying it to both
    const sameNameColumn = firstCol > 0 && firstCol === lastCol;
    if (sameNameColumn) log.push(`${book.name}: First and Last Name use the same column, so the name is split at the comma (before = last name, after = first name).`);
    const namesAt = (r: number): { first: string; last: string } =>
      sameNameColumn ? splitCombinedName(text(r, firstCol)) : { first: firstCol > 0 ? text(r, firstCol) : '', last: lastCol > 0 ? text(r, lastCol) : '' };
    // the unit without a leading building number ("1-00 FUL1A" -> "FUL1A"), like the Resident ETL
    const unitText = (r: number): string => vbaTrim(unitWithoutBuilding(text(r, unitCol)));

    // head-of-household rows (the macro scans the whole sheet for every roommate and takes the first match)
    const hohRows: { row: number; unit: string; moveIn: string; household: string }[] = [];
    if (relationCol > 0) {
      for (let r = headerRow + 1; r <= lastRow; r++) {
        if (isHohValue(text(r, relationCol).toLowerCase())) {
          hohRows.push({ row: r, unit: unitText(r), moveIn: moveInCol > 0 ? text(r, moveInCol) : '', household: householdCol > 0 ? text(r, householdCol) : '' });
        }
      }
    }

    let added = 0;
    const seen = new Map<string, number>();
    for (let r = headerRow + 1; r <= lastRow; r++) {
      const unitVal = unitText(r);
      if (unitVal === '') continue;
      if (occupancyCol > 0 && text(r, occupancyCol).toLowerCase() !== 'current resident') continue;
      const relation = relationCol > 0 ? text(r, relationCol).toLowerCase() : '';
      if (relationCol > 0 && isHohValue(relation)) continue;

      out.startRow(prop);
      out.setString('Unit_Code', unitVal, true);
      out.setString('Property_Code', prop, true);

      const { first: rawFirst, last: rawLast } = namesAt(r);
      if (firstCol > 0 || lastCol > 0) {
        out.setString('Roommate_FirstName', rawFirst);
        out.setString('Roommate_LastName', rawLast);
      }

      if (emailCol > 0) {
        const email = text(r, emailCol);
        const lower = email.toLowerCase();
        out.setString('Roommate_Email ', lower.includes('none@') || lower.includes('noemail@') ? '' : email); // the template header has a trailing space
      }
      if (moveInCol > 0) out.setString('Roommate_MoveIn', text(r, moveInCol));
      if (ssnCol > 0) out.setString('Roommate_SSN', text(r, ssnCol), true);

      if (relationCol > 0) {
        const adult = relation.includes('adult');
        const minor = relation.includes('minor') || relation.includes('dependent');
        // Roommate_Occupant: Adult / Spouse 0, Minor / Dependent -1, else blank
        if (adult || relation === 'spouse') out.setRaw('Roommate_Occupant', 0);
        else if (minor) out.setRaw('Roommate_Occupant', -1);
        // Occupant_Type: Adult / Spouse 1, Minor / Dependent 2, any other text 0, else blank
        if (adult || relation === 'spouse') out.setRaw('Occupant_Type', 1);
        else if (minor) out.setRaw('Occupant_Type', 2);
        else if (text(r, relationCol) !== '') out.setRaw('Occupant_Type', 0);
      }

      phoneCols.forEach((c, i) => {
        if (c > 0) out.setString(`Roommate_PhoneNumber${i + 1}`, formatPhoneUS(text(r, c)), true);
      });

      // Ext_Ref_Tenant_Id: Unit + HOH last + HOH first (no spaces) of the head of household with the same Unit, Move-in and Household Name
      const moveIn = moveInCol > 0 ? text(r, moveInCol) : '';
      const household = householdCol > 0 ? text(r, householdCol) : '';
      const hoh = hohRows.find((h) => h.unit === unitVal && (moveInCol === 0 || h.moveIn === moveIn) && (householdCol === 0 || household === '' || h.household === household));
      const hohNames = hoh ? namesAt(hoh.row) : { first: '', last: '' };
      const hohLast = hohNames.last;
      const hohFirst = hohNames.first;
      if (hohLast !== '' || hohFirst !== '') out.setString('Ext_Ref_Tenant_Id', stripToAlphanumeric(unitVal + hohLast + hohFirst.replace(/ /g, '')), true);

      // duplicates (Unit | Last | First) are highlighted by the macro; here they are counted
      const key = `${unitVal}|${vbaTrim(rawLast)}|${vbaTrim(rawFirst)}`;
      seen.set(key, (seen.get(key) ?? 0) + 1);
      added++;
    }

    // Ext_Ref_Roommate_Id: 1, 2, 3 ... for every row of the property
    let seq = sequence.get(prop.toLowerCase()) ?? 1;
    const idCol = out.col('Ext_Ref_Roommate_Id');
    for (let i = out.rows.length - added; i < out.rows.length; i++) out.rows[i][idCol] = seq++;
    sequence.set(prop.toLowerCase(), seq);

    const dupes = [...seen.values()].filter((n) => n > 1).reduce((a, n) => a + n, 0);
    log.push(`${book.name}: ${added} roommate(s) for ${prop}${dupes > 0 ? `; ${dupes} row(s) share Unit + Last + First name (the macro highlights them)` : ''}.`);
  }
  return result();
}
