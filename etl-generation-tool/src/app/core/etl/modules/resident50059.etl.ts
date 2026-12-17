import { CellValue, EtlModuleResult, EtlTable, ErrorEntry } from '../../models/etl.models';
import { getTemplate } from '../etl-template';
import { SheetGrid } from '../sheet-grid';
import { SourceBook } from '../source-book';
import { assignLikeExcel, cstr, vbaTrim } from '../vba-helpers';

/**
 * Resident50059.bas - the 50059 workflow:
 *   1) Pull_AffResident_From_Report: ResResidents ETL file (first report) -> Aff_Resident A:D (First, Last, Middle, SSN).
 *   2) SSN Extraction file, sheet "Pivot": Head of Household rows matched by name key -> Aff_Resident E:H.
 *   3) Compare A:D with E:H and flag the mismatches.
 *   4) Update_Report_From_AffResident: write the flagged E:H values back into the ResResidents file (SSN / name updates).
 * The ETL produced is the updated ResTenants file. Steps 1-4 run in one pass here (the workbook runs step 4 from a second button).
 */
const SHEET = 'ETL_ResTenants';
export const ROLE_RESRESIDENTS = 'resresidents';
export const ROLE_SSN = 'ssn';

// ---------------------------------------------------------------- name helpers (verbatim ports)

/** NormalizeFullNamePart */
export function normalizeFullNamePart(s: CellValue): string {
  let t = vbaTrim(cstr(s)).toUpperCase();
  if (t === '') return '';
  t = t.replace(/'/g, '').replace(/\./g, '').replace(/,/g, '').replace(/-/g, ' ');
  while (t.includes('  ')) t = t.replace(/  /g, ' ');
  return t;
}

/** BaseNameToken: first token only */
function baseNameToken(fullPart: string): string {
  const t = vbaTrim(fullPart);
  return t === '' ? '' : t.split(' ')[0];
}

/** BuildNameKey: "LASTBASE|FIRSTBASE" */
export function buildNameKey(firstVal: CellValue, lastVal: CellValue): string {
  const fBase = baseNameToken(normalizeFullNamePart(firstVal));
  const lBase = baseNameToken(normalizeFullNamePart(lastVal));
  return fBase === '' && lBase === '' ? '' : `${lBase}|${fBase}`;
}

// ---------------------------------------------------------------- header lookup (binary compare, rows 1-10)

/** FindHeaderRow(ws, text): rows 1..10, `Trim(CStr(cell)) = text` (case-sensitive). */
function findHeaderRow(g: SheetGrid, text: string): number {
  for (let r = 1; r <= 10; r++) {
    const lastCol = g.lastColInRow(r);
    for (let c = 1; c <= lastCol; c++) {
      if (g.isError(r, c)) continue;
      if (vbaTrim(cstr(g.value(r, c))) === text) return r;
    }
  }
  return 0;
}

/** FindHeaderColumn(ws, headerRow, text) */
function findHeaderColumn(g: SheetGrid, headerRow: number, text: string): number {
  const lastCol = g.lastColInRow(headerRow);
  for (let c = 1; c <= lastCol; c++) {
    if (g.isError(headerRow, c)) continue;
    if (vbaTrim(cstr(g.value(headerRow, c))) === text) return c;
  }
  return 0;
}

const countA = (cells: CellValue[]) => cells.filter((v) => v !== null && cstr(v) !== '').length;

/** `Cells(r,c).Value = Trim$(CStr(x))` on a General cell. */
const asCell = (v: CellValue): CellValue => assignLikeExcel(vbaTrim(cstr(v)), false);

interface AffRow {
  /** A:D (from the ResResidents file) */
  left: CellValue[];
  /** E:H (from the SSN extract) */
  right: CellValue[];
  /** highlighted mismatch per column pair */
  hit: boolean[];
}

const MISMATCH_LOG_LIMIT = 300;

export function buildResident50059(books: SourceBook[]): EtlModuleResult {
  const issues: ErrorEntry[] = [];
  const log: string[] = [];
  const first = books.find((b) => b.role === ROLE_RESRESIDENTS);
  const second = books.find((b) => b.role === ROLE_SSN);
  const empty: EtlTable = { sheet: SHEET, title: getTemplate(SHEET).title, headers: [...getTemplate(SHEET).headers], rows: [] };

  const stop = (file: string, column: string, message: string) => {
    issues.push({ sheet: SHEET, column, row: 0, message: `${message} File: ${file}.`, file });
    log.push(`${file}: ${message}`);
  };

  if (!first || !second) {
    // Pull_AffResident_From_Report: "Invalid or missing Report Path" when either path is empty.
    issues.push({ sheet: SHEET, column: 'Source files', row: 0, message: 'Invalid or missing Report Path: both the ResResidents ETL file and the SSN Extraction file are required.' });
    return { tables: [empty], issues, log };
  }

  // ---- 1) first report -> Aff_Resident A:D
  const g = first.firstSheet();
  if (!g) {
    stop(first.name, 'Sheet', 'Unable to open report file.');
    return { tables: [empty], issues, log };
  }
  const headerRow = findHeaderRow(g, 'First_Name');
  if (headerRow === 0) {
    stop(first.name, 'First_Name', "'First_Name' header not found. Unable to detect header row in first report.");
    return { tables: [empty], issues, log };
  }
  const colFirst = findHeaderColumn(g, headerRow, 'First_Name');
  const colLast = findHeaderColumn(g, headerRow, 'Last_Name');
  const colMiddle = findHeaderColumn(g, headerRow, 'Middle_Name');
  const colSsn = findHeaderColumn(g, headerRow, 'Social_Security_Number');
  if (!colFirst || !colLast || !colMiddle || !colSsn) {
    stop(first.name, 'First_Name / Last_Name / Middle_Name / Social_Security_Number', 'One or more required headers not found in the first report. Required: First_Name, Last_Name, Middle_Name, Social_Security_Number.');
    return { tables: [empty], issues, log };
  }

  // The ETL as it will be written back: header row (as found) and every row below it.
  const width = Math.max(g.lastColInRow(headerRow), colFirst, colLast, colMiddle, colSsn);
  const headers: string[] = [];
  for (let c = 1; c <= width; c++) headers.push(g.isError(headerRow, c) ? '' : cstr(g.value(headerRow, c)));
  const lastSheetRow = g.maxRow;
  const rows: CellValue[][] = [];
  for (let r = headerRow + 1; r <= lastSheetRow; r++) {
    const row: CellValue[] = [];
    for (let c = 1; c <= width; c++) row.push(g.isError(r, c) ? null : g.value(r, c));
    rows.push(row);
  }
  const at = (r: number) => rows[r - headerRow - 1];

  const lastRow = g.lastRowInColumn(colFirst);
  const aff: AffRow[] = [];
  const srcRowOfAff: number[] = [];
  if (lastRow > headerRow) {
    for (let r = headerRow + 1; r <= lastRow; r++) {
      if (g.lastColInRow(r) > 0) {
        aff.push({
          left: [colFirst, colLast, colMiddle, colSsn].map((c) => asCell(g.value(r, c))),
          right: [null, null, null, null],
          hit: [false, false, false, false],
        });
        srcRowOfAff.push(r);
      }
    }
  }
  // Aff_Resident rows are contiguous from row 3; lastAffRow = last row with a value in column A.
  let lastAff = 0;
  aff.forEach((a, i) => {
    if (a.left[0] !== null && cstr(a.left[0]) !== '') lastAff = i + 1;
  });

  // ---- 2) SSN extract, sheet Pivot -> E:H
  let pivotOk = false;
  const pg = second.sheet('Pivot');
  if (!pg) stop(second.name, 'Pivot', "Sheet 'Pivot' not found in SSN extract file.");
  else {
    const hr2 = findHeaderRow(pg, 'Last Name');
    if (hr2 === 0) stop(second.name, 'Last Name', "'Last Name' header not found in Pivot sheet.");
    else {
      const pLast = findHeaderColumn(pg, hr2, 'Last Name');
      const pFirst = findHeaderColumn(pg, hr2, 'First Name');
      const pMiddle = findHeaderColumn(pg, hr2, 'Middle Name');
      const pSsn = findHeaderColumn(pg, hr2, 'SSN number');
      const pType = findHeaderColumn(pg, hr2, 'Type Of Resident');
      if (!pLast || !pFirst || !pMiddle || !pSsn || !pType) {
        stop(second.name, 'Last Name / First Name / Middle Name / SSN number / Type Of Resident', 'One or more required headers not found on Pivot sheet. Required: Last Name, First Name, Middle Name, SSN number, Type Of Resident.');
      } else {
        pivotOk = true;
        const dict = new Map<string, CellValue[]>();
        const lastRow2 = pg.lastRowInColumn(pLast);
        for (let r = hr2 + 1; r <= lastRow2; r++) {
          if (pg.lastColInRow(r) === 0) continue;
          if (vbaTrim(cstr(pg.value(r, pType))).toUpperCase() !== 'HEAD OF HOUSEHOLD') continue;
          dict.set(buildNameKey(pg.value(r, pFirst), pg.value(r, pLast)), [pFirst, pLast, pMiddle, pSsn].map((c) => asCell(pg.value(r, c))));
        }
        log.push(`${second.name}: ${dict.size} Head of Household record(s) in Pivot.`);
        for (let i = 0; i < lastAff; i++) {
          const key = buildNameKey(aff[i].left[0], aff[i].left[1]);
          if (key.length > 1 && dict.has(key)) aff[i].right = [...dict.get(key)!];
        }
      }
    }
  }

  // ---- 3) compare A:D with E:H
  const mismatches: string[] = [];
  const LABEL = ['First Name', 'Last Name', 'Middle Name', 'SSN'];
  for (let i = 0; i < lastAff; i++) {
    if (countA(aff[i].right) === 0) continue;
    for (let j = 0; j < 4; j++) {
      const l = vbaTrim(cstr(aff[i].left[j]));
      const rr = vbaTrim(cstr(aff[i].right[j]));
      if (l.toLowerCase() !== rr.toLowerCase()) {
        aff[i].hit[j] = true;
        mismatches.push(`Row ${srcRowOfAff[i]}: ${LABEL[j]} "${l}" -> "${rr}"`);
      }
    }
  }

  // ---- 4) Update_Report_From_AffResident: write the flagged E:H values back
  const cols = [colFirst, colLast, colMiddle, colSsn];
  let updated = 0;
  let unmatched = 0;
  const ssnText = (r: number) => cstr(at(r)?.[colSsn - 1] ?? null);
  const lastSrcRow = lastRow;
  for (let i = 0; i < lastAff; i++) {
    const a = aff[i];
    if (countA([...a.left, ...a.right]) === 0) continue;
    if (!a.hit.some(Boolean)) continue;

    let srcRow = 0;
    const origSsn = vbaTrim(cstr(a.left[3]));
    if (origSsn !== '') {
      // Range.Find(xlWhole, not case-sensitive) starts after the first cell: rows 2.., then wraps to row 1.
      for (let r = Math.max(2, headerRow + 1); r <= lastSheetRow && srcRow === 0; r++) {
        if (ssnText(r).toLowerCase() === origSsn.toLowerCase()) srcRow = r;
      }
    }
    if (srcRow === 0) {
      // Fallback by normalised first + last name. NormalizeName is not defined anywhere in the workbook VBA
      // that was extracted; the module's own NormalizeFullNamePart is used for it.
      const f = normalizeFullNamePart(a.left[0]);
      const l = normalizeFullNamePart(a.left[1]);
      for (let r = headerRow + 1; r <= lastSrcRow; r++) {
        const row = at(r);
        if (normalizeFullNamePart(row[colFirst - 1]) === f && normalizeFullNamePart(row[colLast - 1]) === l) {
          srcRow = r;
          break;
        }
      }
    }
    if (srcRow === 0) {
      unmatched++;
      continue;
    }
    for (let j = 0; j < 4; j++) {
      if (a.hit[j]) {
        at(srcRow)[cols[j] - 1] = a.right[j];
        updated++;
      }
    }
  }

  const compared = aff.slice(0, lastAff).filter((a) => countA(a.right) > 0).length;
  log.push(`${first.name}: ${aff.length} resident row(s) read; ${compared} matched to the SSN extract; ${mismatches.length} mismatch(es); ${updated} cell(s) updated.`);
  if (unmatched > 0) log.push(`${unmatched} mismatched row(s) could not be located in the ResResidents file and were skipped.`);
  if (pivotOk && compared === 0) log.push('No ResResidents rows matched a Head of Household in the SSN extract.');
  mismatches.slice(0, MISMATCH_LOG_LIMIT).forEach((m) => log.push(`Updated from SSN extract - ${m}`));
  if (mismatches.length > MISMATCH_LOG_LIMIT) log.push(`... and ${mismatches.length - MISMATCH_LOG_LIMIT} more.`);

  const title = headerRow >= 2 ? cstr(g.value(1, 1)) || getTemplate(SHEET).title : getTemplate(SHEET).title;
  return { tables: [{ sheet: SHEET, title, headers, rows }], issues, log };
}
