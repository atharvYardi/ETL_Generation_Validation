import { MAPPING_SETS } from '../../mapping/mapping.models';
import { CellValue, ErrorEntry, EtlModuleResult } from '../../models/etl.models';
import { EtlSheetBuilder, getTemplate } from '../etl-template';
import { formatMdy, parseVbaDateString, utcDate } from '../excel-dates';
import { BuildContext, propertyFromFileName } from '../property-lookup';
import { SheetGrid } from '../sheet-grid';
import { SourceBook } from '../source-book';
import { alphanumericOnly, cstr, vbaTrim } from '../vba-helpers';
import { deriveLeaseDatesFromMoveIn, LEASE_TERM_DAYS } from '../resident-lease-dates';
import { resolveReportProperty } from './report-property';
import { todayOf } from './roommate.etl';

/**
 * Resident.Pull_Mapped_Columns_To_ETL_Tenant (standard flow, not 50059): Rent Roll + CommUnit ETL file + All Active Resident report
 * -> ETL_ResTenants. The macro reads its Resident_Filter sheet; here the same cells come from the Source-to-Voyager Mapping page
 * ("Resident columns" = S5:T28, "Resident match key" = N13:P14) and the Property Code is taken per file (see report-property.ts).
 *
 * The workbook's ETL_ResTenants sheet (Sheet15) reacts to every cell the macro writes (Worksheet_Change): it splits names, builds
 * Ext_Ref_Tenant_Id, sets Status and fills the lease/move dates. Those handlers are reproduced in `onWrite` / `autoFill`, in the
 * same order the macro writes, because the macro's later steps (the Active Resident match) depend on their result.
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

/** lower-case header -> header as the template spells it */
const CANON = new Map<string, string>(getTemplate(SHEET).headers.filter((h) => h !== '').map((h) => [h.toLowerCase(), h]));

// ------------------------------------------------------------------ one ETL row (the cells the macro / Sheet15 wrote)

interface Cell {
  v: string | number | Date;
  /** The cell was formatted "@" (the macro does `NumberFormat = "@"` before it writes): text stays text. */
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

  /** `NumberFormat = "mm/dd/yyyy"`: the cell is no longer text. */
  dateFormat(k: string): void {
    this.textFmt.delete(k);
    const c = this.cells.get(k);
    if (c) c.text = false;
  }
}

const isDateValue = (v: string | number | Date): Date | null => (v instanceof Date ? v : typeof v === 'string' ? parseVbaDateString(vbaTrim(v)) : null);

/** VBA `DateAdd("yyyy", n, d)` / `DateAdd("m", n, d)`: the day is clamped to the length of the target month. */
function addMonths(d: Date, months: number): Date {
  const total = d.getUTCFullYear() * 12 + d.getUTCMonth() + months;
  const y = Math.floor(total / 12);
  const m = total - y * 12;
  const dim = new Date(Date.UTC(y, m + 1, 0)).getUTCDate();
  return utcDate(y, m + 1, Math.min(d.getUTCDate(), dim));
}

// ------------------------------------------------------------------ Sheet15 handlers

/** Sheet15.HandleNameProcessing for one row: "Last, First M" in Last_Name (+ First_Name) -> Last_Name / First_Name. */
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

/** Sheet15.HandleExtRefTenantId: Unit_Code & Last_Name & First_Name (as they are, spaces included). */
function processExtRef(row: TenantRow): void {
  const unit = row.text(K.unit);
  const last = row.text(K.last);
  const first = row.text(K.first);
  if (unit !== '' && last !== '' && first !== '') row.put(K.ext, unit + last + first);
}

/**
 * Sheet15.HandleStatusColumn: 0 without a move-out date; with one, 1 when it is not after today and 4 otherwise.
 * The macro compares the cell Value with Date: the move-out cells are text ("@"), and VBA ranks a String Variant above a
 * numeric/Date one, so a text date always gives 4. A real date is compared as a date.
 */
function processStatus(row: TenantRow, today: Date): void {
  if (row.text(K.first) === '' || row.text(K.last) === '') return;
  const mo = row.cells.get(K.moveOut);
  const d = mo ? isDateValue(mo.v) : null;
  let status = 0;
  if (mo && d) status = mo.v instanceof Date ? (d.getTime() <= today.getTime() ? 1 : 4) : 4;
  row.cells.set(K.status, { v: status, text: false });
}

/** Worksheet_Change for a single written cell: names, then Ext_Ref_Tenant_Id, then Status. */
function onWrite(row: TenantRow, k: string, today: Date): void {
  if (k === K.first || k === K.last) processName(row);
  if (k === K.ext || k === K.unit || k === K.first || k === K.last) processExtRef(row);
  if (k === K.status || k === K.moveOut || k === K.first || k === K.last) processStatus(row, today);
}

/** Sheet15.AutoFillLeaseAndMoveDates (runs after every write, so the final state is what counts). */
function autoFill(row: TenantRow): void {
  // Lease_Sign_Date / Lease_To_Date are derived in `deriveLeaseDates` (Move-In Date fallback), after every source has been read.
  if (!row.cells.has(K.notice)) {
    const mo = row.cells.get(K.moveOut);
    const d = mo ? isDateValue(mo.v) : null;
    if (d) row.put(K.notice, addMonths(d, -1));
  }
}

// ------------------------------------------------------------------ source-sheet helpers (Resident.bas)

const cleanText = (s: string): string => vbaTrim(s.replace(/\r/g, '').replace(/\n/g, '').replace(/\u00A0/g, ''));
const normHeader = (s: string): string => s.replace(/ /g, '').replace(/\//g, '').toUpperCase();

/** Resident.FindHeaderColumnSmartExact(ws, name, headerRow - 10, headerRow + 10): header text alone or with the cell below it. */
function smart(g: SheetGrid, name: string, headerRow: number): number {
  const start = Math.max(1, headerRow - 10);
  const end = headerRow + 10;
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

/** Resident.GetHeaderRowFromMappings: the row where most mapped source headers are found (ties: the row met first). */
function headerRowFromMappings(cells: TextCell[], keys: string[]): number {
  const counts = new Map<number, number>();
  for (const key of keys) {
    const k = vbaTrim(key).toLowerCase();
    if (k === '') continue;
    const hit = cells.find((x) => x.t.includes(k));
    if (hit) counts.set(hit.r, (counts.get(hit.r) ?? 0) + 1);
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

/** Resident.ParseTenantName: "Last, First Middle" -> LastFirst (a one-letter middle name is dropped, a longer one is kept after a space). */
export function parseTenantName(raw: string): string {
  const name = vbaTrim(raw);
  if (name === '') return '';
  const parts = name.split(',');
  if (parts.length < 2) return name.replace(/ /g, '');
  const lastName = vbaTrim(parts[0]);
  const firstLast = vbaTrim(parts[1]).split(' ');
  const firstName = firstLast[0];
  let middle = firstLast.length >= 2 ? firstLast[1] : '';
  if (middle.length === 1) middle = '';
  return middle !== '' ? `${lastName}${firstName} ${middle}` : `${lastName}${firstName}`;
}

/** Resident_Filter!S5:T28: source header -> targets, in sheet order ("|" joins several targets of one source). */
export function readMapping(ctx?: BuildContext): [string, string[]][] {
  const rows = ctx?.options?.mappings?.['resident-columns'] ?? MAPPING_SETS.find((s) => s.id === 'resident-columns')!.defaults;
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

function readKeyHeaders(ctx?: BuildContext): { unit: string; tenant: string } {
  const rows = ctx?.options?.mappings?.['resident-keys'] ?? MAPPING_SETS.find((s) => s.id === 'resident-keys')!.defaults;
  return { unit: vbaTrim(rows[0]?.target ?? ''), tenant: vbaTrim(rows[1]?.target ?? '') };
}

// ------------------------------------------------------------------ the three passes

interface Context {
  mapping: [string, string[]][];
  keys: { unit: string; tenant: string };
  today: Date;
  log: string[];
  issues: ErrorEntry[];
}

const fileIssue = (cx: Context, file: string, column: string, message: string): void => {
  cx.issues.push({ sheet: SHEET, column, row: 0, message, file });
  cx.log.push(`${file}: skipped (${message})`);
};

/** Pull_Mapped_Columns_To_ETL_Tenant: the Rent Roll rows (one ETL row per tenant). */
function primaryPass(cx: Context, book: SourceBook, g: SheetGrid, prop: string): TenantRow[] {
  const cells = textCells(g);
  const headerRow = headerRowFromMappings(cells, cx.mapping.map(([k]) => k));
  if (headerRow === 0) {
    fileIssue(cx, book.name, 'Unit_Code', 'Could not detect the header row from the mapping in the Rent Roll (none of the mapped source columns was found).');
    return [];
  }

  // tenant / name source: the first mapped source that feeds First_Name or Last_Name (or has "person" / "tenant" in its name)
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
    fileIssue(cx, book.name, 'First_Name', 'Could not determine the tenant / name source column from the mapping.');
    return [];
  }
  const tenantCol = smart(g, tenantSource, headerRow);
  if (tenantCol === 0) {
    fileIssue(cx, book.name, 'First_Name', `Tenant column (${tenantSource}) not found in the Rent Roll.`);
    return [];
  }
  const aptCol = smart(g, 'Apt Nbr', headerRow);

  // tenant rows, without report / total / vacant / household lines
  const tenantRows: number[] = [];
  const lastRow = g.lastRowInColumn(tenantCol);
  for (let r = headerRow + 1; r <= lastRow; r++) {
    const cv = vbaTrim(cstr(g.value(r, tenantCol)));
    if (cv === '') continue;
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
      tenantRows.forEach((sr, i) => {
        const row = rows[i];
        const raw = cstr(g.value(sr, srcCol));
        row.put(dk, tn === 'Ext_Ref_Tenant_Id' ? alphanumericOnly(raw) : raw, true);
        row.put(K.property, prop, true);
        wrote = true;
        onWrite(row, dk, cx.today);
      });
    }
  }
  for (const row of rows) autoFill(row);
  return wrote ? rows : [];
}

interface CommIndex {
  g: SheetGrid;
  headerRow: number;
  /** "unit|property" -> first source row */
  rows: Map<string, number>;
  /** address field -> source column */
  cols: [string, number][];
}

const ADDRESS_PAIRS: [string, string][] = [
  ['Address_1', 'Address1'],
  ['Address_2', 'Address2'],
  ['City', 'City'],
  ['State', 'State'],
  ['Zip_Code', 'Zipcode'],
];

/** PopulateAddressFromSecondFile: index of one CommUnit ETL file (null = the macro stops for this file). */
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
  const propCol = smart(g, 'Property_Code', headerRow) || smart(g, 'PropertyCode', headerRow) || smart(g, 'Property', headerRow);
  if (propCol === 0) {
    cx.issues.push({ sheet: SHEET, column: 'Address1', row: 0, file: book.name, message: 'Property_Code column not found in the CommUnit ETL file; no addresses were taken from it.' });
    return null;
  }
  const rows = new Map<string, number>();
  const last = g.lastRowInColumn(unitCol);
  for (let r = headerRow + 1; r <= last; r++) {
    const k = `${vbaTrim(cstr(g.value(r, unitCol)))}|${vbaTrim(cstr(g.value(r, propCol))).toLowerCase()}`;
    if (!rows.has(k)) rows.set(k, r);
  }
  const cols: [string, number][] = [];
  for (const [src, dest] of ADDRESS_PAIRS) {
    const c = smart(g, src, headerRow);
    if (c > 0) cols.push([dest.toLowerCase(), c]);
  }
  return { g, headerRow, rows, cols };
}

/** Address, City, State, Zip from the CommUnit ETL file, matched on Unit_Code and Property_Code. Returns the number of rows matched. */
function addressPass(cx: Context, rows: TenantRow[], prop: string, comm: CommIndex[]): number {
  let matched = 0;
  for (const row of rows) {
    const unit = vbaTrim(row.text(K.unit));
    if (unit === '') continue;
    for (const ix of comm) {
      const sr = ix.rows.get(`${unit}|${prop.toLowerCase()}`);
      if (sr === undefined) continue;
      for (const [dest, col] of ix.cols) row.put(dest, cstr(ix.g.value(sr, col)), true);
      matched++;
      break;
    }
  }
  return matched;
}

const HOH = new Set(['HEAD OF HOUSEHOLD', 'HEAD', 'HOH']);

/** PopulateFromThirdReport: Middle_Name, SSN, e-mail, phones ... of the head of household. Returns the number of rows matched. */
function thirdReportPass(cx: Context, rows: TenantRow[], book: SourceBook): number {
  const g = book.firstSheet();
  if (!g || cx.keys.unit === '' || cx.keys.tenant === '') return 0;
  const headerRow = headerRowFromMappings(textCells(g), cx.mapping.map(([k]) => k)) || 1;
  const relCol = smart(g, 'Relationship', headerRow) || smart(g, 'Relation', headerRow) || smart(g, 'Rel', headerRow);
  const unitCol = smart(g, cx.keys.unit, headerRow);
  const tenantCol = smart(g, cx.keys.tenant, headerRow);
  if (unitCol === 0 || tenantCol === 0) {
    cx.log.push(`${book.name}: the match key columns "${cx.keys.unit}" / "${cx.keys.tenant}" were not found; nothing was taken from this report.`);
    return 0;
  }
  const srcLast = g.lastRowInColumn(unitCol);

  // mapped source columns of this report
  const sources = cx.mapping
    .map(([key, targets]) => ({ key, targets, col: smart(g, key, headerRow) }))
    .filter((s) => s.col > 0);

  // key of the ETL rows: letters and digits of Ext_Ref_Tenant_Id, first row wins (rows after the last key are not scanned)
  const keyMap = (): Map<string, TenantRow> => {
    const m = new Map<string, TenantRow>();
    let lastWithKey = -1;
    rows.forEach((r, i) => {
      if (r.text(K.ext) !== '') lastWithKey = i;
    });
    for (let i = 0; i <= lastWithKey; i++) {
      const k = alphanumericOnly(rows[i].text(K.ext)).toUpperCase();
      if (!m.has(k)) m.set(k, rows[i]);
    }
    return m;
  };
  let index = keyMap();
  let matched = 0;

  for (let r = headerRow + 1; r <= srcLast; r++) {
    const su = vbaTrim(cstr(g.value(r, unitCol)));
    const st = vbaTrim(cstr(g.value(r, tenantCol)));
    if (su === '' || st === '') continue;
    const row = index.get(alphanumericOnly(su + vbaTrim(parseTenantName(st))).toUpperCase());
    if (!row) continue;
    if (relCol > 0 && !HOH.has(vbaTrim(cstr(g.value(r, relCol))).toUpperCase())) continue; // only the head of household
    matched++;

    let extWritten = false;
    for (const s of sources) {
      for (const tn of s.targets) {
        const dest = CANON.get(tn.toLowerCase());
        if (!dest) continue;
        const dk = dest.toLowerCase();
        const value = g.value(r, s.col);
        if (tn === 'Middle_Name') {
          // "Last, First M": only a one-letter middle initial is kept
          const raw = vbaTrim(cstr(value));
          let mid = '';
          if (raw.includes(',')) {
            const np = raw.split(',');
            if (np.length >= 2) {
              const parts = vbaTrim(np[1]).split(' ');
              if (parts.length === 2 && parts[1].length === 1) mid = parts[1];
            }
          }
          row.put(dk, mid);
        } else if (tn.slice(0, 12) === 'Phone_Number') {
          const raw = vbaTrim(cstr(value));
          const clean = vbaTrim(raw.replace(/W:/gi, '').replace(/C:/gi, '').replace(/F:/gi, '').replace(/Fax:/gi, ''));
          const low = raw.toLowerCase();
          const target = low.includes('w:') ? 'Phone_Number_1' : low.includes('c:') ? 'Phone_Number_4' : low.includes('f:') || low.includes('fax:') ? 'Phone_Number_3' : 'Phone_Number_2';
          if (tn === target) row.put(dk, clean);
        } else if (tn === 'Ext_Ref_Tenant_Id') {
          row.put(dk, alphanumericOnly(cstr(value)), true);
          extWritten = true;
        } else {
          row.put(dk, cstr(value), true);
        }
        onWrite(row, dk, cx.today);
      }
    }
    if (extWritten) index = keyMap();
  }
  for (const row of rows) autoFill(row);
  return matched;
}

const fmtDate = (d: Date): string => formatMdy(d);

// ------------------------------------------------------------------ module

interface Group {
  code: string;
  rentRolls: SourceBook[];
  actives: SourceBook[];
}

export function buildResidents(books: SourceBook[], ctx?: BuildContext): EtlModuleResult {
  const out = new EtlSheetBuilder(SHEET);
  const log: string[] = [];
  const issues: ErrorEntry[] = [];
  const cx: Context = { mapping: readMapping(ctx), keys: readKeyHeaders(ctx), today: todayOf(ctx), log, issues };

  const rentRolls = books.filter((b) => b.role === 'rentroll');
  const actives = books.filter((b) => b.role === 'active');
  const comms = books.filter((b) => b.role === 'communit');

  if (cx.mapping.length === 0) {
    issues.push({ sheet: SHEET, column: 'Unit_Code', row: 0, message: 'The Resident columns mapping is empty. Map the Rent Roll columns on the Source-to-Voyager Mapping page.' });
    return { tables: [out.build()], issues, log };
  }

  // one group per property: its rent roll(s) and its All Active Resident report(s)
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
  const manual = vbaTrim(ctx?.options?.values?.['propertyCode'] ?? '');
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

  // CommUnit ETL file(s): addresses of every property
  const comm: CommIndex[] = [];
  for (const b of comms) {
    const ix = indexCommUnits(cx, b);
    if (ix) comm.push(ix);
    else log.push(`${b.name}: no Unit_Code column found, addresses cannot be taken from it.`);
  }
  if (comms.length === 0) log.push('No CommUnit ETL file: Address1, Address2, City, State and Zipcode stay blank.');

  const total = groups.size;
  let no = 0;
  for (const group of [...groups.values()]) {
    no++;
    const rows: TenantRow[] = [];
    for (const rr of group.rentRolls) {
      const g = rr.firstSheet();
      if (!g) {
        log.push(`${rr.name}: skipped (no sheet).`);
        continue;
      }
      rows.push(...primaryPass(cx, rr, g, group.code));
    }
    const addr = comm.length > 0 ? addressPass(cx, rows, group.code, comm) : 0;
    for (const row of rows) autoFill(row);

    let heads = 0;
    for (const a of group.actives) heads += thirdReportPass(cx, rows, a);
    if (group.actives.length === 0 && rows.length > 0) {
      issues.push({ sheet: SHEET, column: 'Middle_Name', row: 0, message: `No All Active Resident report for property ${group.code}: Middle_Name, SSN, Email and phone numbers are blank.` });
    }
    const derived = new Map(deriveLeaseDatesFromMoveIn(rows, K).map((d) => [d.row, d] as const));

    for (const row of rows) {
      const d = derived.get(row);
      if (d) {
        const at = out.nextSheetRow;
        // Using the Move-In Date when a lease date is missing is the normal fallback, so it is not an error: only the run log
        // counts it. Real inconsistencies of the derived dates are still reported below.
        if (d.termError) issues.push({ sheet: SHEET, column: 'Lease_To_Date', row: at, message: `Lease_To_Date is not exactly ${LEASE_TERM_DAYS} days after the Move-In Date ${fmtDate(d.moveIn)}.` });
        if (d.beforeFrom) issues.push({ sheet: SHEET, column: 'Lease_To_Date', row: at, message: `Lease_To_Date derived from the Move-In Date (+${LEASE_TERM_DAYS} days) is before the Lease_From_Date taken from the Rent Roll. Check the lease dates.` });
      }
      out.startRow(group.code);
      for (const [k, cell] of row.cells) {
        const header = CANON.get(k);
        if (!header) continue;
        if (typeof cell.v === 'string') out.setString(header, cell.v, cell.text);
        else out.setRaw(header, cell.v as CellValue);
      }
    }
    log.push(
      `Property ${group.code} (${no} of ${total}): ${rows.length} resident(s) from ${group.rentRolls.map((b) => b.name).join(', ')}; ` +
        `${addr} address(es) from the CommUnit file; ${heads} head(s) of household matched in the Active Resident report.`,
    );
    if (derived.size > 0) {
      const count = (h: string) => [...derived.values()].filter((d) => d.fields.includes(h)).length;
      log.push(
        `Property ${group.code}: default lease dates derived from the Move-In Date for ${derived.size} resident(s) ` +
          `(Lease_Sign_Date ${count('Lease_Sign_Date')}, Lease_From_Date ${count('Lease_From_Date')}, Lease_To_Date ${count('Lease_To_Date')} = Move-In + ${LEASE_TERM_DAYS} days). Dates found in the Rent Roll were kept.`,
      );
    }
  }
  return { tables: [out.build()], issues, log };
}
