import { CellValue, ErrorEntry, EtlModuleResult } from '../../models/etl.models';
import { EtlSheetBuilder } from '../etl-template';
import { parseVbaDateString } from '../excel-dates';
import { resolveReportProperty } from '../modules/report-property';
import { BuildContext, propertyFromFileName } from '../property-lookup';
import { SheetGrid } from '../sheet-grid';
import { SourceBook } from '../source-book';
import { cstr, vbaTrim } from '../vba-helpers';
import { REALPAGE_MAPPING_SETS } from './realpage-mapping';
import { realPageTemplate } from './realpage-templates';
import { deriveLeaseDatesFromMoveIn, LEASE_TERM_DAYS } from '../resident-lease-dates';
import { formatMdy } from '../excel-dates';
import { addMonths, stripToAlphanumeric, todayOf, unitWithoutBuilding } from './realpage-utils';

/**
 * RealPage Resident.bas: Pull_Mapped_Columns_To_ETL_Tenant (Rent Roll + Contact Level Contact report + CommUnit ETL file -> ETL_ResTenants).
 *
 * The macro runs four steps against the same sheet, in this order, and the sheet's Worksheet_Change handler (Sheet15) reacts to every
 * cell any of them writes; both are reproduced here:
 *   1. primary pass   - every mapped Rent Roll column is copied to its ETL column(s) for the tenant rows (Sub Journal = RESIDENT and
 *                       "Unit/Lease Status" contains "Occupied" filters, report / total / vacant lines skipped);
 *   2. third report   - Contact Level Contact report: the head of household with the same Unit + First + Last name (or, when its Unit
 *                       is blank, the same First + Last name) overwrites the mapped columns (Middle_Name = initial);
 *   3. Lease date fallback - blank or unmapped Lease_Sign_Date / Lease_From_Date <- Move_In_Date;
 *                       blank Lease_To_Date <- Move_In_Date + 365 days (ETL Generation tool rule);
 *   4. address file   - CommUnit ETL file: Address1, Address2, City, State, Zipcode by Unit_Code (+ Property_Code);
 *   5. CleanExtRefTenantIdColumn - Ext_Ref_Tenant_Id letters and digits only.
 */

const SHEET = 'ETL_ResTenants';

const K = {
  property: 'property_code',
  unit: 'unit_code',
  status: 'status',
  first: 'first_name',
  last: 'last_name',
  ext: 'ext_ref_tenant_id',
  moveIn: 'move_in_date',
  sign: 'lease_sign_date',
  notice: 'notice_date',
  from: 'lease_from_date',
  to: 'lease_to_date',
  moveOut: 'move_out_date',
} as const;

const CANON = new Map<string, string>(realPageTemplate(SHEET).headers.filter((h) => h !== '').map((h) => [h.toLowerCase(), h]));

// ------------------------------------------------------------------ one ETL row (the cells the macro / Sheet15 wrote)

interface Cell {
  v: string | number | Date;
  /** The cell was formatted "@" (the macro sets `NumberFormat = "@"` before it writes): text stays text. */
  text: boolean;
}

class TenantRow {
  readonly cells = new Map<string, Cell>();
  private readonly textFmt = new Set<string>();
  constructor(readonly property: string) {}

  /** `Cells(r, c).Value` as a String (Empty -> ""). */
  text(k: string): string {
    const c = this.cells.get(k);
    return c ? cstr(c.v as never) : '';
  }

  /** `Cells(r, c).Value = v`; `asText` = `NumberFormat = "@"` first. Assigning "" empties the cell. */
  put(k: string, v: string | number | Date, asText = false): void {
    if (asText) this.textFmt.add(k);
    if (typeof v === 'string' && v === '') {
      this.cells.delete(k);
      return;
    }
    this.cells.set(k, { v, text: this.textFmt.has(k) });
  }

  /** `NumberFormat = "mm/dd/yyyy"`: the cell is a date cell, not a text cell. */
  dateFormat(k: string): void {
    this.textFmt.delete(k);
    const c = this.cells.get(k);
    if (c) c.text = false;
  }
}

/** `IsDate(v)` -> the date. */
const asDate = (v: string | number | Date): Date | null => (v instanceof Date ? v : typeof v === 'string' ? parseVbaDateString(vbaTrim(v)) : null);

// ------------------------------------------------------------------ Sheet15 handlers (Worksheet_Change)

/** HandleNameProcessing: "Last, First M" in Last_Name (+ ", " + First_Name) -> Last_Name / First_Name (a one-letter second name is dropped). */
function processName(row: TenantRow): void {
  const lastRaw = row.text(K.last);
  const firstRaw = row.text(K.first);
  if (lastRaw === '' && firstRaw === '') return;
  let full = vbaTrim(lastRaw);
  if (firstRaw !== '') full = `${full}, ${vbaTrim(firstRaw)}`;
  const parts = full.split(',');
  if (parts.length < 2) return;
  const lastName = vbaTrim(parts[0]);
  const temp = vbaTrim(parts[1]).split(' ');
  let firstName = vbaTrim(temp[0]);
  if (temp.length >= 2 && vbaTrim(temp[1]).length > 1) firstName = `${firstName} ${vbaTrim(temp[1])}`;
  row.put(K.last, lastName);
  row.put(K.first, firstName);
}

/** HandleExtRefTenantId: StripToAlphanumeric(Unit_Code & Last_Name & First_Name) when all three are filled. */
function processExtRef(row: TenantRow): void {
  const unit = row.text(K.unit);
  const last = row.text(K.last);
  const first = row.text(K.first);
  if (unit !== '' && last !== '' && first !== '') row.put(K.ext, stripToAlphanumeric(unit + last + first));
}

/**
 * HandleStatusColumn: 0 without a move-out date; with one, 1 when it is not after today and 4 otherwise. The macro compares the cell
 * Value with `Date`; the move-out cells are text ("@"), and VBA ranks a String Variant above a Date, so a text date always gives 4.
 */
function processStatus(row: TenantRow, today: Date): void {
  if (row.text(K.first) === '' || row.text(K.last) === '') return;
  const mo = row.cells.get(K.moveOut);
  const d = mo ? asDate(mo.v) : null;
  let status = 0;
  if (mo && d) status = mo.v instanceof Date ? (d.getTime() <= today.getTime() ? 1 : 4) : 4;
  row.cells.set(K.status, { v: status, text: false });
}

/**
 * AutoFillLeaseAndMoveDates (runs after every change): Notice_Date from Move_Out_Date - 1 month.
 * Lease Sign / From / To are filled in `deriveLeaseDatesFromMoveIn` after all sources are read.
 */
function autoFill(row: TenantRow): void {
  const moveOut = row.cells.get(K.moveOut);
  if (!row.cells.has(K.notice) && moveOut) {
    const d = asDate(moveOut.v);
    if (d) row.put(K.notice, addMonths(d, -1));
  }
}

/** Worksheet_Change for a single written cell: names, lease dates, Ext_Ref_Tenant_Id, Status (the handler's order). */
function onWrite(row: TenantRow, k: string, today: Date): void {
  if (k === K.first || k === K.last) processName(row);
  autoFill(row);
  if (k === K.ext || k === K.unit || k === K.first || k === K.last) processExtRef(row);
  if (k === K.status || k === K.moveOut || k === K.first || k === K.last) processStatus(row, today);
}

// ------------------------------------------------------------------ source-sheet helpers (Resident.bas)

const cleanText = (s: string): string => vbaTrim(s.replace(/\r/g, '').replace(/\n/g, '').replace(/\u00A0/g, ''));
const normHeader = (s: string): string => s.replace(/ /g, '').replace(/\//g, '').toUpperCase();

/** FindHeaderColumnSmartExact(ws, name, headerRow - 10, headerRow + 10): header text alone or with the cell below it. */
function smart(g: SheetGrid, name: string, headerRow: number, span = 10): number {
  const start = Math.max(1, headerRow - span);
  const end = Math.max(start, headerRow + span);
  const target = normHeader(name);
  for (let r = start; r <= end; r++) {
    const lastCol = g.lastColInRow(r);
    for (let c = 1; c <= lastCol; c++) {
      const [ar, ac] = g.mergeAnchor(r, c);
      const textVal = cleanText(g.text(ar, ac));
      const nextVal = cleanText(g.text(r + 1, c));
      if (normHeader(textVal) === target || normHeader(textVal + nextVal) === target) return c;
    }
  }
  return 0;
}

interface TextCell {
  r: number;
  t: string;
}

/** Every non-empty cell as (row, lower-case text), row by row: what `Cells.Find(..., xlValues, xlPart)` walks over. */
function textCells(g: SheetGrid): TextCell[] {
  const out: TextCell[] = [];
  for (let r = 1; r <= g.maxRow; r++) {
    for (let c = 1; c <= g.maxCol; c++) {
      const t = g.text(r, c);
      if (t !== '') out.push({ r, t: t.toLowerCase() });
    }
  }
  return out;
}

/** The row with the most hits (ties: the row met first), and that count. */
function bestRow(counts: Map<number, number>): { row: number; count: number } {
  let row = 0;
  let count = 0;
  for (const [r, n] of counts) {
    if (n > count) {
      count = n;
      row = r;
    }
  }
  return { row, count };
}

/**
 * GetHeaderRowFromMappings: the row where most mapped source headers are found (ties: the row met first). The macro looks for the
 * FIRST cell that merely contains each header ("Unit" also matches a title line such as "Community Unit Report"), so a title row can win
 * and the real header row is then read as data (a row reading "Unit | Name | Name"). TOOL IMPROVEMENT: the row whose cells EQUAL the
 * mapped headers is used when it matches more of them than the macro's row does.
 */
function headerRowFromMappings(cells: TextCell[], keys: string[]): number {
  const counts = new Map<number, number>();
  const exact = new Map<number, number>();
  for (const key of keys) {
    const k = vbaTrim(key).toLowerCase();
    if (k === '') continue;
    const hit = cells.find((x) => x.t.includes(k));
    if (hit) counts.set(hit.r, (counts.get(hit.r) ?? 0) + 1);
    const nk = normHeader(key);
    const rowsWithKey = new Set(cells.filter((x) => normHeader(cleanText(x.t)) === nk).map((x) => x.r));
    for (const r of rowsWithKey) exact.set(r, (exact.get(r) ?? 0) + 1);
  }
  const macro = bestRow(counts);
  const strict = bestRow(exact);
  return strict.count > macro.count ? strict.row : macro.row;
}

/** IsExtRefTenantIdColumn: the header's letters spell "extreftenantid". */
const isExtRefHeader = (header: string): boolean => header.toLowerCase().replace(/[^a-z]/g, '') === 'extreftenantid';

// ------------------------------------------------------------------ mapping tables

type Mapping = [string, string[]][];

/** Resident_Filter!S5:T28: source header -> targets, in sheet order. */
export function readResidentMapping(ctx?: BuildContext): Mapping {
  const rows = ctx?.options?.mappings?.['resident-columns'] ?? REALPAGE_MAPPING_SETS.find((s) => s.id === 'resident-columns')!.defaults;
  const map = new Map<string, string[]>();
  for (const r of rows) {
    const s = vbaTrim(r.source);
    const t = vbaTrim(r.target);
    if (s === '' || t === '') continue;
    const list = map.get(s);
    if (list) list.push(t);
    else map.set(s, [t]);
  }
  return [...map.entries()];
}

interface KeyHeaders {
  unit: string;
  first: string;
  last: string;
}

/** Resident_Filter!N14, P14, Q14: the Contact Level Contact report columns that identify a person. */
function readKeyHeaders(ctx?: BuildContext): KeyHeaders {
  const rows = ctx?.options?.mappings?.['resident-keys'] ?? REALPAGE_MAPPING_SETS.find((s) => s.id === 'resident-keys')!.defaults;
  return { unit: vbaTrim(rows[0]?.target ?? ''), first: vbaTrim(rows[1]?.target ?? ''), last: vbaTrim(rows[2]?.target ?? '') };
}

interface Context {
  mapping: Mapping;
  keys: KeyHeaders;
  today: Date;
  statusFilter: string;
  log: string[];
  issues: ErrorEntry[];
}

const fileIssue = (cx: Context, file: string, column: string, message: string): void => {
  cx.issues.push({ sheet: SHEET, column, row: 0, message, file });
  cx.log.push(`${file}: skipped (${message})`);
};

// ------------------------------------------------------------------ 1. primary pass

/** Pull_Mapped_Columns_To_ETL_Tenant: the Rent Roll rows (one ETL row per tenant). */
function primaryPass(cx: Context, book: SourceBook, g: SheetGrid, prop: string): TenantRow[] {
  const headerRow = headerRowFromMappings(textCells(g), cx.mapping.map(([k]) => k));
  if (headerRow === 0) {
    fileIssue(cx, book.name, 'Unit_Code', 'Could not detect header row from mapping in the source file (none of the mapped source columns was found).');
    return [];
  }

  // GetPreferredTenantSourceName: the first mapped source that feeds First_Name / Last_Name or has "person" / "tenant" in its name
  let tenantSource = '';
  for (const [key, targets] of cx.mapping) {
    const t = `|${targets.join('|').toLowerCase()}|`;
    const lk = key.toLowerCase();
    if (t.includes('|first_name|') || t.includes('|last_name|') || lk.includes('person') || lk.includes('tenant')) {
      tenantSource = key;
      break;
    }
  }
  if (tenantSource === '') tenantSource = cx.mapping.find(([key]) => smart(g, key, headerRow) > 0)?.[0] ?? '';
  if (tenantSource === '') {
    fileIssue(cx, book.name, 'First_Name', 'Could not determine tenant/name source column from mapping.');
    return [];
  }
  const tenantCol = smart(g, tenantSource, headerRow);
  if (tenantCol === 0) {
    fileIssue(cx, book.name, 'First_Name', `Tenant column (${tenantSource}) not found in source.`);
    return [];
  }

  const subJournalCol = smart(g, 'Sub Journal', headerRow) || smart(g, 'SubJournal', headerRow);
  const statusCol = cx.statusFilter !== '' ? smart(g, cx.statusFilter, headerRow) : 0;
  if (cx.statusFilter !== '' && statusCol === 0) cx.log.push(`${book.name}: the status filter column "${cx.statusFilter}" was not found; no Occupied filter is applied.`);
  const aptCol = smart(g, 'Apt Nbr', headerRow);

  // tenant rows, without report / total / vacant / household lines
  const tenantRows: number[] = [];
  const lastRow = g.lastRowInColumn(tenantCol);
  for (let r = headerRow + 1; r <= lastRow; r++) {
    const cv = vbaTrim(cstr(g.value(r, tenantCol)));
    if (cv === '') continue;
    // a repeated header line ("Unit | Name ...") is not a tenant (TOOL IMPROVEMENT: the macro would write it as a resident)
    if (normHeader(cv) === normHeader(tenantSource)) continue;
    if (subJournalCol > 0 && vbaTrim(cstr(g.value(r, subJournalCol))).toUpperCase() !== 'RESIDENT') continue;
    if (statusCol > 0 && !cstr(g.value(r, statusCol)).toLowerCase().includes('occupied')) continue;
    const u = cv.toUpperCase();
    if (['REPORT', 'VERSION', 'TOTAL', 'HOUSEHOLD', 'SUMMARY'].some((w) => u.includes(w))) continue;
    if (aptCol > 0 && vbaTrim(cstr(g.value(r, aptCol))) === '') continue;
    if (u.includes('VACANT')) continue;
    tenantRows.push(r);
  }

  const rows = tenantRows.map(() => new TenantRow(prop));
  let wrote = false;
  for (const [key, targets] of cx.mapping) {
    const srcCol = smart(g, key, headerRow);
    if (srcCol === 0) continue;
    for (const tn of targets) {
      const dest = CANON.get(tn.toLowerCase());
      if (!dest) continue;
      const dk = dest.toLowerCase();
      const ext = isExtRefHeader(dest);
      tenantRows.forEach((sr, i) => {
        const row = rows[i];
        const raw = cstr(g.value(sr, srcCol));
        // Unit_Code: "1-00 FUL1A" -> "FUL1A" (the building number is not part of the unit code)
        row.put(dk, ext ? stripToAlphanumeric(raw) : dk === K.unit ? unitWithoutBuilding(raw) : raw, true);
        row.put(K.property, prop, true);
        wrote = true;
        onWrite(row, dk, cx.today);
      });
    }
  }
  return wrote ? rows : [];
}

// ------------------------------------------------------------------ 2. Contact Level Contact report (PopulateFromThirdReport)

const HOH = new Set(['HEAD OF HOUSEHOLD', 'HEAD', 'HOH']);
const SEP = '\u0001';

/** Returns the number of ETL rows that found a head of household in the report. */
function thirdReportPass(cx: Context, rows: TenantRow[], book: SourceBook): number {
  const g = book.firstSheet();
  const { unit: unitHeader, first: firstHeader, last: lastHeader } = cx.keys;
  if (!g || unitHeader === '' || firstHeader === '' || lastHeader === '') return 0;
  const headerRow = headerRowFromMappings(textCells(g), cx.mapping.map(([k]) => k)) || 1;
  const relCol = smart(g, 'Relationship', headerRow) || smart(g, 'Relation', headerRow) || smart(g, 'Rel', headerRow);
  const unitCol = smart(g, unitHeader, headerRow);
  const firstCol = smart(g, firstHeader, headerRow);
  const lastCol = smart(g, lastHeader, headerRow);
  if (unitCol === 0 || firstCol === 0 || lastCol === 0) {
    cx.log.push(`${book.name}: the match key columns "${unitHeader}" / "${firstHeader}" / "${lastHeader}" were not all found; nothing was taken from this report.`);
    return 0;
  }
  const srcLast = g.lastRowInColumn(unitCol);

  // phase 1: Unit + First + Last, phase 2: First + Last where the report's Unit is blank; first matching row of the report wins
  const byFull = new Map<string, number>();
  const byName = new Map<string, number>();
  for (let r = headerRow + 1; r <= srcLast; r++) {
    const su = vbaTrim(unitWithoutBuilding(cstr(g.value(r, unitCol))));
    const sFirst = vbaTrim(cstr(g.value(r, firstCol)));
    const sLast = vbaTrim(cstr(g.value(r, lastCol)));
    if (sFirst === '' || sLast === '') continue;
    if (relCol > 0 && !HOH.has(vbaTrim(cstr(g.value(r, relCol))).toUpperCase())) continue; // only the head of household
    const full = `${su.toUpperCase()}${SEP}${sFirst.toUpperCase()}${SEP}${sLast.toUpperCase()}`;
    if (!byFull.has(full)) byFull.set(full, r);
    if (su === '') {
      const nm = `${sFirst.toUpperCase()}${SEP}${sLast.toUpperCase()}`;
      if (!byName.has(nm)) byName.set(nm, r);
    }
  }

  const sources = cx.mapping.map(([key, targets]) => ({ key, targets, col: smart(g, key, headerRow) })).filter((s) => s.col > 0);

  let matched = 0;
  let unmatched = 0;
  for (const row of rows) {
    const etlUnit = vbaTrim(row.text(K.unit));
    const etlFirst = vbaTrim(row.text(K.first));
    const etlLast = vbaTrim(row.text(K.last));
    if (etlFirst === '' || etlLast === '') continue;
    const r =
      byFull.get(`${etlUnit.toUpperCase()}${SEP}${etlFirst.toUpperCase()}${SEP}${etlLast.toUpperCase()}`) ?? byName.get(`${etlFirst.toUpperCase()}${SEP}${etlLast.toUpperCase()}`);
    if (r === undefined) {
      unmatched++; // the macro highlights these rows
      continue;
    }
    matched++;
    for (const s of sources) {
      for (const tn of s.targets) {
        const dest = CANON.get(tn.toLowerCase());
        if (!dest) continue;
        const dk = dest.toLowerCase();
        const value = g.value(r, s.col);
        if (tn === 'Middle_Name') {
          // a single letter stays (capital), a word becomes its first letter (capital)
          const raw = vbaTrim(cstr(value));
          row.put(dk, raw === '' ? '' : raw.length === 1 ? raw.toUpperCase() : raw.slice(0, 1).toUpperCase());
        } else if (isExtRefHeader(dest)) {
          row.put(dk, stripToAlphanumeric(cstr(value)), true);
        } else {
          row.put(dk, cstr(value), true);
        }
        onWrite(row, dk, cx.today);
      }
    }
  }
  if (unmatched > 0) cx.log.push(`${book.name}: ${unmatched} resident(s) found no head of household in this report (the macro highlights them).`);
  return matched;
}

// ------------------------------------------------------------------ 3. FixLeaseDates

/**
 * FixLeaseDates: only rows down to the last row that has a Lease_From_Date are looked at; a blank Lease_From_Date takes the
 * Move_In_Date (when it is a date) and a blank Lease_To_Date becomes Lease_From_Date + 1 year. Returns the rows that stay without
 * a Lease_From_Date.
 */
function fixLeaseDates(cx: Context, rows: TenantRow[]): { filledFrom: number; filledTo: number } {
  let lastIdx = -1;
  rows.forEach((r, i) => {
    if (r.cells.has(K.from)) lastIdx = i;
  });
  let filledFrom = 0;
  let filledTo = 0;
  for (let i = 0; i <= lastIdx; i++) {
    const row = rows[i];
    if (vbaTrim(row.text(K.from)) === '') {
      const mi = row.cells.get(K.moveIn);
      const d = mi ? asDate(mi.v) : null;
      if (d) {
        row.dateFormat(K.from);
        row.put(K.from, d);
        onWrite(row, K.from, cx.today);
        filledFrom++;
      }
    }
    if (vbaTrim(row.text(K.to)) === '') {
      const from = row.cells.get(K.from);
      const d = from ? asDate(from.v) : null;
      if (d) {
        row.dateFormat(K.to);
        row.put(K.to, addMonths(d, 12));
        onWrite(row, K.to, cx.today);
        filledTo++;
      }
    }
  }
  return { filledFrom, filledTo };
}

// ------------------------------------------------------------------ 4. CommUnit ETL file (PopulateAddressFromSecondFile)

interface CommIndex {
  g: SheetGrid;
  /** "unit|property" (lower-case property) -> first source row; just "unit" when the file has no property column */
  rows: Map<string, number>;
  hasProperty: boolean;
  /** ETL column key -> source column */
  cols: [string, number][];
}

const ADDRESS_TARGETS = ['address1', 'address2', 'city', 'state', 'zipcode'];

function indexCommUnits(cx: Context, book: SourceBook): CommIndex | null {
  const g = book.firstSheet();
  if (!g) return null;
  const headerRow = headerRowFromMappings(textCells(g), cx.mapping.map(([k]) => k)) || 1;
  let unitCol = smart(g, 'Unit_Code', headerRow);
  if (unitCol === 0) {
    for (const [k, targets] of cx.mapping) {
      if (targets.some((t) => t.toLowerCase() === 'unit_code')) {
        unitCol = smart(g, k, headerRow);
        break;
      }
    }
  }
  if (unitCol === 0) return null;
  const propCol = ['Property_Code', 'PropertyCode', 'Property', 'Building_Id', 'Bldg_Code'].reduce((c, n) => c || smart(g, n, headerRow), 0);

  // address targets and the source header the mapping names for them (a later mapping row overwrites an earlier one)
  const addrSource = new Map<string, string>();
  for (const [key, targets] of cx.mapping) {
    for (const t of targets) if (ADDRESS_TARGETS.includes(t.toLowerCase())) addrSource.set(t.toLowerCase(), vbaTrim(key));
  }
  const cols: [string, number][] = [];
  for (const [dest, src] of addrSource) {
    const c = smart(g, src, headerRow);
    if (c > 0) cols.push([dest, c]);
  }

  const rows = new Map<string, number>();
  const last = g.lastRowInColumn(unitCol);
  for (let r = headerRow + 1; r <= last; r++) {
    const u = vbaTrim(unitWithoutBuilding(cstr(g.value(r, unitCol))));
    const k = propCol > 0 ? `${u}|${vbaTrim(cstr(g.value(r, propCol))).toLowerCase()}` : u;
    if (!rows.has(k)) rows.set(k, r);
  }
  return { g, rows, hasProperty: propCol > 0, cols };
}

/** Returns the number of ETL rows that found their address. */
function addressPass(cx: Context, rows: TenantRow[], prop: string, comm: CommIndex[]): number {
  let matched = 0;
  for (const row of rows) {
    const unit = vbaTrim(row.text(K.unit));
    if (unit === '') continue;
    for (const ix of comm) {
      const sr = ix.rows.get(ix.hasProperty ? `${unit}|${prop.toLowerCase()}` : unit);
      if (sr === undefined) continue;
      for (const [dest, col] of ix.cols) {
        row.put(dest, cstr(ix.g.value(sr, col)), true);
        onWrite(row, dest, cx.today);
      }
      matched++;
      break;
    }
  }
  return matched;
}

// ------------------------------------------------------------------ module

interface Group {
  code: string;
  rentRolls: SourceBook[];
  actives: SourceBook[];
}

export function buildResidentsRealPage(books: SourceBook[], ctx?: BuildContext): EtlModuleResult {
  const out = new EtlSheetBuilder(SHEET, realPageTemplate(SHEET));
  const log: string[] = [];
  const issues: ErrorEntry[] = [];
  const values = ctx?.options?.values;
  const cx: Context = { mapping: readResidentMapping(ctx), keys: readKeyHeaders(ctx), today: todayOf(values), statusFilter: vbaTrim(values?.['statusFilterColumn'] ?? 'Unit/Lease Status'), log, issues };

  const rentRolls = books.filter((b) => b.role === 'rentroll');
  const actives = books.filter((b) => b.role === 'active');
  const comms = books.filter((b) => b.role === 'communit');

  if (cx.mapping.length === 0) {
    issues.push({ sheet: SHEET, column: 'Unit_Code', row: 0, message: 'The Resident columns mapping is empty. Map the Rent Roll columns on the Source to Voyager Mapping page.' });
    return { tables: [out.build()], issues, log };
  }

  // one group per property: its rent roll(s) and its Contact Level Contact report(s)
  const groups = new Map<string, Group>();
  const groupOf = (code: string): Group => {
    const k = code.toLowerCase();
    let g = groups.get(k);
    if (!g) groups.set(k, (g = { code, rentRolls: [], actives: [] }));
    return g;
  };
  for (const b of rentRolls) {
    const code = resolveReportProperty(b.name, ctx, rentRolls.length, SHEET, log, issues);
    if (code !== null) groupOf(code).rentRolls.push(b);
  }
  const manual = vbaTrim(values?.['propertyCode'] ?? '');
  for (const b of actives) {
    let code: string | null = actives.length === 1 && manual !== '' ? manual : (propertyFromFileName(b.name, ctx?.lookup ?? null)?.code ?? null);
    if (code === null && actives.length === 1 && groups.size === 1) code = [...groups.values()][0].code;
    const g = code !== null ? groups.get(code.toLowerCase()) : undefined;
    if (!g) {
      const where = code === null ? 'its property could not be told from the file name' : `there is no Rent Roll for property ${code}`;
      issues.push({ sheet: SHEET, column: 'Middle_Name', row: 0, file: b.name, message: `${b.name} was not used: ${where}.` });
      log.push(`${b.name}: not used (${where}).`);
      continue;
    }
    g.actives.push(b);
  }

  const comm: CommIndex[] = [];
  for (const b of comms) {
    const ix = indexCommUnits(cx, b);
    if (ix) comm.push(ix);
    else log.push(`${b.name}: no Unit_Code column found, addresses cannot be taken from it.`);
  }
  if (comms.length === 0) log.push('No CommUnit ETL file: Address1, Address2, City, State and Zipcode stay as the Rent Roll has them.');

  const total = groups.size;
  let no = 0;
  for (const group of [...groups.values()]) {
    no++;
    const rows: TenantRow[] = [];
    for (const rr of group.rentRolls) {
      const g = rr.firstSheet(); // Workbooks.Open(...).Sheets(1)
      if (!g) {
        log.push(`${rr.name}: skipped (no sheet).`);
        continue;
      }
      rows.push(...primaryPass(cx, rr, g, group.code));
    }

    let heads = 0;
    for (const a of group.actives) heads += thirdReportPass(cx, rows, a);
    if (group.actives.length === 0 && rows.length > 0) log.push(`No Contact Level Contact report for property ${group.code}: Middle_Name and the contact columns come from the Rent Roll only.`);

    const fixed = fixLeaseDates(cx, rows);
    const addr = comm.length > 0 ? addressPass(cx, rows, group.code, comm) : 0;

    // CleanExtRefTenantIdColumn: letters and digits only (the sheet's change handler then rebuilds complete rows)
    for (const row of rows) {
      if (row.cells.has(K.ext)) {
        row.put(K.ext, stripToAlphanumeric(row.text(K.ext)), true);
        onWrite(row, K.ext, cx.today);
      }
    }

    for (const row of rows) {
      out.startRow(group.code);
      for (const [k, cell] of row.cells) {
        const header = CANON.get(k);
        if (!header) continue;
        if (typeof cell.v === 'string') out.setString(header, cell.v, cell.text);
        else out.setRaw(header, cell.v as CellValue);
      }
    }
    const noFrom = rows.filter((r) => !r.cells.has(K.from)).length;
    log.push(
      `Property ${group.code} (${no} of ${total}): ${rows.length} resident(s) from ${group.rentRolls.map((b) => b.name).join(', ')}; ` +
        `${heads} matched in the Contact Level Contact report; ${addr} address(es) from the CommUnit file; ` +
        `FixLeaseDates filled ${fixed.filledFrom} Lease_From_Date and ${fixed.filledTo} Lease_To_Date.`,
    );
    if (noFrom > 0) log.push(`Property ${group.code}: ${noFrom} resident(s) have no Lease_From_Date (FixLeaseDates only fills rows above the last Lease_From_Date of the sheet).`);
  }
  return { tables: [out.build()], issues, log };
}