import { ErrorEntry, EtlModuleResult } from '../../models/etl.models';
import { parseVbaDateString } from '../excel-dates';
import { EtlSheetBuilder } from '../etl-template';
import { BuildContext } from '../property-lookup';
import { SheetGrid } from '../sheet-grid';
import { SourceBook } from '../source-book';
import { alphanumericOnly, vbaTrim } from '../vba-helpers';
import { resolveReportProperty } from './report-property';

/**
 * Roommate.Pull_ResRoommates_Full_WithNames: All Active Resident Report -> ETL_ResRoommates (household members except the HOH).
 * Source header names are the Resident_Filter defaults (S11 Name = "Household Member Name", S18 Email, S19 Phone Number).
 * All cell reads use `.Text` (what Excel displays). The Property Code (Resident_Filter!E22) is taken per file (see report-property.ts).
 */

const SHEET = 'ETL_ResRoommates';
export const NAME_HEADER = 'Household Member Name';
export const EMAIL_HEADER = 'Email';
export const PHONE_HEADER = 'Phone Number';
const MOVE_IN_HEADERS = ['Move In', 'Move-In', 'MoveIn', 'Move In Date', 'Move-In Date'];
const DOB_HEADERS = ['dob', 'date of birth', 'birth', 'birth date'];
const RELATION_HEADERS = ['relation', 'relationship', 'rel', 'relationship to hoh'];
const SSN_HEADERS = ['SSN', 'Social Security Number', 'Social Security #', 'Soc Sec', 'SSN #'];

/** Roommate.CleanString: Chr(160), CR, LF, Tab -> space, then Excel TRIM (outer spaces off, inner runs collapsed). */
export function cleanString(s: string): string {
  return s
    .replace(/[\u00A0\r\n\t]/g, ' ')
    .replace(/ {2,}/g, ' ')
    .replace(/^ +| +$/g, '');
}

const textAt = (g: SheetGrid, r: number, c: number): string => (r < 1 || c < 1 ? '' : g.text(r, c));

/** Roommate.FindHeaderColumnSmartExact: header text + the cell below it, spaces and "/" removed, upper-cased. */
export function smartExact(g: SheetGrid, headerName: string, rowStart: number, rowEnd: number): number {
  const target = headerName.replace(/ /g, '').replace(/\//g, '').toUpperCase();
  for (let r = rowStart; r <= rowEnd; r++) {
    if (r < 1) continue;
    const lastCol = g.lastColInRow(r);
    for (let c = 1; c <= lastCol; c++) {
      const [ar, ac] = g.mergeAnchor(r, c);
      const combined = (cleanString(g.text(ar, ac)) + cleanString(textAt(g, r + 1, c))).replace(/ /g, '').replace(/\//g, '').toUpperCase();
      if (combined === target) return c;
    }
  }
  return 0;
}

/** Roommate.FindHeaderColumnSmartPartial: header text + " " + the cell below, contains the (lower-cased) name. */
export function smartPartial(g: SheetGrid, headerName: string, rowStart: number, rowEnd: number): number {
  const target = cleanString(headerName).toLowerCase();
  for (let r = rowStart; r <= rowEnd; r++) {
    if (r < 1) continue;
    const lastCol = g.lastColInRow(r);
    for (let c = 1; c <= lastCol; c++) {
      const [ar, ac] = g.mergeAnchor(r, c);
      const combined = `${cleanString(g.text(ar, ac))} ${cleanString(textAt(g, r + 1, c))}`.toLowerCase();
      if (combined.includes(target)) return c;
    }
  }
  return 0;
}

/** Exact, then partial, in the rows around the header row. */
function findColumn(g: SheetGrid, name: string, headerRow: number): number {
  return smartExact(g, name, headerRow - 5, headerRow + 5) || smartPartial(g, name, headerRow - 5, headerRow + 5);
}

function findFirst(g: SheetGrid, names: string[], headerRow: number): number {
  for (const n of names) {
    const c = findColumn(g, n, headerRow);
    if (c > 0) return c;
  }
  return 0;
}

/** `Cells.Find(What, LookIn:=xlValues, LookAt:=xlPart)`: first cell, row by row, whose text contains the name (case-insensitive). */
function findPart(g: SheetGrid, what: string): number {
  const w = what.toLowerCase();
  for (let r = 1; r <= g.maxRow; r++) {
    for (let c = 1; c <= g.maxCol; c++) {
      if (!g.isEmpty(r, c) && g.text(r, c).toLowerCase().includes(w)) return r;
    }
  }
  return 0;
}

/** `relVal Like "*hoh*" Or "*head*" ...` (lower-case text). */
const isHoh = (rel: string, withDots: boolean): boolean => rel.includes('hoh') || rel.includes('head') || (withDots && rel.includes('h.o.h'));

/** Names as the macro splits them: "Last, First [M]" or (no comma) "First ... Last". */
export function splitName(raw: string): { last: string; first: string } {
  let last = '';
  let first = '';
  if (raw === '') return { last, first };
  const comma = raw.indexOf(',');
  if (comma >= 0) {
    last = vbaTrim(raw.slice(0, comma));
    const block = vbaTrim(raw.slice(comma + 1));
    if (block !== '') {
      const tokens = block.split(' ');
      if (tokens.length >= 2 && vbaTrim(tokens[tokens.length - 1]).length === 1) first = vbaTrim(tokens.slice(0, -1).join(' '));
      else first = block;
    }
  } else {
    const tokens = raw.split(' ');
    if (tokens.length >= 2) {
      last = vbaTrim(tokens[tokens.length - 1]);
      first = vbaTrim(tokens.slice(0, -1).join(' '));
    } else last = raw;
  }
  return { last, first };
}

/** Age in whole years on `today` (DateDiff("yyyy") minus one when the birthday has not come yet). */
export function ageOn(dob: Date, today: Date): number {
  let age = today.getUTCFullYear() - dob.getUTCFullYear();
  const m = dob.getUTCMonth();
  const tm = today.getUTCMonth();
  if (m > tm || (m === tm && dob.getUTCDate() > today.getUTCDate())) age--;
  return age;
}

export function todayOf(ctx?: BuildContext): Date {
  const iso = /^(\d{4})-(\d{2})-(\d{2})$/.exec(ctx?.options?.values?.['today'] ?? '');
  if (iso) return new Date(Date.UTC(+iso[1], +iso[2] - 1, +iso[3]));
  const n = new Date();
  return new Date(Date.UTC(n.getFullYear(), n.getMonth(), n.getDate()));
}

/** Report column names entered in "Roommate columns" (Source to Voyager Mapping); a blank name = the standard header names above. */
export interface RoommateMapped {
  unit: string;
  name: string;
  email: string;
  moveIn: string;
  ssn: string;
  phone: string;
  relation: string;
  dob: string;
  all: string[];
}

export function roommateMapped(ctx?: BuildContext): RoommateMapped {
  const own = ctx?.options?.mappings?.['roommate-columns'] ?? [];
  const pick = (target: string): string => {
    const hit = own.find((r) => vbaTrim(r.target).toLowerCase() === target.toLowerCase() && vbaTrim(r.source) !== '');
    return hit ? vbaTrim(hit.source) : '';
  };
  return {
    unit: pick('Unit_Code'),
    name: pick('Household Member Name'),
    email: pick('Roommate_Email'),
    moveIn: pick('Roommate_MoveIn'),
    ssn: pick('Roommate_SSN'),
    phone: pick('Phone Number'),
    relation: pick('Relationship'),
    dob: pick('Date of Birth'),
    all: own.map((r) => vbaTrim(r.source)).filter((s) => s !== ''),
  };
}

/** The row that holds most of the mapped source headers (only used when "Household Member Name" is not in the report). */
function headerRowFromMapped(g: SheetGrid, sources: string[]): number {
  const counts = new Map<number, number>();
  for (const s of sources) {
    const r = findPart(g, s);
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

/** A column named in "Roommate columns" (exact, then partial); 0 when blank or not found, so the standard names are used. */
function mappedColumn(g: SheetGrid, name: string, headerRow: number): number {
  return name === '' ? 0 : findColumn(g, name, headerRow);
}

export function buildRoommates(books: SourceBook[], ctx?: BuildContext): EtlModuleResult {
  const out = new EtlSheetBuilder(SHEET);
  const log: string[] = [];
  const issues: ErrorEntry[] = [];
  const fail = (column: string, message: string, file: string) => {
    issues.push({ sheet: SHEET, column, row: 0, message, file });
    log.push(`${file}: skipped (${message})`);
  };
  const today = todayOf(ctx);
  const sequence = new Map<string, number>(); // Ext_Ref_Roommate_Id counter per property
  const mapped = roommateMapped(ctx);

  for (const book of books) {
    const g = book.firstSheet();
    if (!g) {
      log.push(`${book.name}: skipped (no sheet).`);
      continue;
    }
    const propCode = resolveReportProperty(book.name, ctx, books.length, SHEET, log, issues);
    if (propCode === null) continue;

    let headerRow = findPart(g, 'Household Member Name');
    // reports with other column names: the header row is the one that holds the columns entered in "Roommate columns"
    if (headerRow === 0) headerRow = headerRowFromMapped(g, mapped.all);
    if (headerRow === 0) {
      fail(
        'Roommate_LastName',
        `Cannot find header 'Household Member Name' in ${book.name}.${mapped.all.length === 0 ? " If the report uses other column names, enter them in Source to Voyager Mapping > Roommate columns." : ''}`,
        book.name,
      );
      continue;
    }
    const unitCol =
      mappedColumn(g, mapped.unit, headerRow) ||
      smartExact(g, 'Apt#', headerRow - 1, headerRow + 1) ||
      smartExact(g, 'Apt', headerRow - 1, headerRow + 1) ||
      smartExact(g, 'Unit', headerRow - 1, headerRow + 1);
    if (unitCol === 0) {
      fail('Unit_Code', `Could not find the Apt/Unit column in ${book.name}.`, book.name);
      continue;
    }
    // a column entered in "Roommate columns" wins; blank (or not found) keeps the standard header names
    const nameCol = mappedColumn(g, mapped.name, headerRow) || findColumn(g, NAME_HEADER, headerRow);
    const emailCol = mappedColumn(g, mapped.email, headerRow) || (EMAIL_HEADER ? findColumn(g, EMAIL_HEADER, headerRow) : 0);
    const moveInCol = mappedColumn(g, mapped.moveIn, headerRow) || findFirst(g, MOVE_IN_HEADERS, headerRow);
    const dobCol = mappedColumn(g, mapped.dob, headerRow) || findFirst(g, DOB_HEADERS, headerRow);
    const relationCol = mappedColumn(g, mapped.relation, headerRow) || findFirst(g, RELATION_HEADERS, headerRow);
    const phoneCol = mappedColumn(g, mapped.phone, headerRow) || (PHONE_HEADER ? findColumn(g, PHONE_HEADER, headerRow) : 0);
    const ssnCol = mappedColumn(g, mapped.ssn, headerRow) || findFirst(g, SSN_HEADERS, headerRow);
    // The macro reads Cells(r, relationCol / nameCol) for the Ext_Ref_Tenant_Id; with column 0 it stops with run-time error 1004.
    if (relationCol === 0 || nameCol === 0) {
      fail('Roommate_LastName', `Could not find the ${nameCol === 0 ? `"${NAME_HEADER}"` : 'Relation'} column in ${book.name} (the macro stops with a run-time error here).`, book.name);
      continue;
    }

    const lastRow = g.lastRowInColumn(unitCol);
    const text = (r: number, c: number) => vbaTrim(g.text(r, c));

    // First head-of-household row of every unit (the macro scans the whole sheet for each roommate).
    const hohRowOfUnit = new Map<string, number>();
    for (let r = headerRow + 1; r <= lastRow; r++) {
      const u = text(r, unitCol);
      if (!hohRowOfUnit.has(u) && isHoh(text(r, relationCol).toLowerCase(), false)) hohRowOfUnit.set(u, r);
    }

    let added = 0;
    for (let r = headerRow + 1; r <= lastRow; r++) {
      const unitVal = text(r, unitCol);
      if (unitVal === '') continue;
      if (isHoh(text(r, relationCol).toLowerCase(), true)) continue; // head of household is not a roommate

      out.startRow(propCode);
      out.setString('Unit_Code', unitVal, true);
      out.setString('Property_Code', propCode, true);

      const { last, first } = splitName(text(r, nameCol));
      out.setString('Roommate_LastName', last);
      out.setString('Roommate_FirstName', first);
      if (emailCol > 0) out.setString('Roommate_Email ', text(r, emailCol)); // the template header has a trailing space
      if (moveInCol > 0) out.setString('Roommate_MoveIn', text(r, moveInCol));
      if (ssnCol > 0) out.setString('Roommate_SSN', text(r, ssnCol));

      // age -> occupant fields
      let age = -1;
      if (dobCol > 0) {
        const dob = parseVbaDateString(text(r, dobCol));
        if (dob) age = ageOn(dob, today);
      }
      if (age >= 18) out.setRaw('Roommate_Occupant', 0);
      else if (age >= 0) out.setRaw('Roommate_Occupant', -1);
      out.setRaw('Occupant_Type', age >= 18 ? 1 : age >= 0 ? 2 : 0);

      // phone: "W:" work -> 1, "C:" cell -> 4, "F:"/"Fax:" -> 3, otherwise 2
      if (phoneCol > 0) {
        const raw = text(r, phoneCol);
        if (raw !== '') {
          const clean = vbaTrim(raw.replace(/W:/gi, '').replace(/C:/gi, '').replace(/F:/gi, '').replace(/Fax:/gi, ''));
          const lower = raw.toLowerCase();
          const target = lower.includes('w:') ? 'Roommate_PhoneNumber1' : lower.includes('c:') ? 'Roommate_PhoneNumber4' : lower.includes('f:') || lower.includes('fax:') ? 'Roommate_PhoneNumber3' : 'Roommate_PhoneNumber2';
          out.setString(target, clean);
        }
      }

      // Ext_Ref_Tenant_Id = unit + HOH last name + HOH first name (no spaces), letters and digits only
      const hohRow = hohRowOfUnit.get(unitVal);
      if (hohRow !== undefined) {
        const hoh = splitName(text(hohRow, nameCol)); // the macro splits the HOH name with the same rules
        if (hoh.last !== '') out.setString('Ext_Ref_Tenant_Id', alphanumericOnly(unitVal + hoh.last + hoh.first.replace(/ /g, '')), true);
      }

      added++;
    }

    // Ext_Ref_Roommate_Id: 1, 2, 3 ... for every row of the property
    let seq = sequence.get(propCode.toLowerCase()) ?? 1;
    const idCol = out.col('Ext_Ref_Roommate_Id');
    const firstRow = out.rows.length - added;
    for (let i = firstRow; i < out.rows.length; i++) out.rows[i][idCol] = seq++;
    sequence.set(propCode.toLowerCase(), seq);

    log.push(`${book.name}: ${added} roommate(s) for ${propCode}.`);
  }
  return { tables: [out.build()], issues, log };
}