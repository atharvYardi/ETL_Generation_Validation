import { CoaLite, ErrorEntry, EtlModuleResult } from '../../models/etl.models';
import { EtlSheetBuilder } from '../etl-template';
import { resolveReportProperty } from '../modules/report-property';
import { parseGoLive } from '../modules/security-deposit.etl';
import { BuildContext } from '../property-lookup';
import { SheetGrid } from '../sheet-grid';
import { SourceBook } from '../source-book';
import { vbaTrim } from '../vba-helpers';
import { REALPAGE_MAPPING_SETS } from './realpage-mapping';
import { realPageTemplate } from './realpage-templates';
import { dataRowCountAfterHeader, pickBestWorksheet, sheetNameScore } from '../workbook-sheet-picker';
import { dayBefore, firstOfPreviousMonth, parseVbaNumber, stripToAlphanumeric, trimmedText, trimmedValue, unitWithoutBuilding } from './realpage-utils';

/**
 * RealPage ChgPrepay.bas: PullChgPrepayToETL_FinCharges (AR Aging report -> ETL_FinCharges + ETL_FinPrePayments).
 *
 * Differences to the MRI BostonPost macro (see docs/04-realpage-etl.md): the five source columns (Unit, Resident, Charge Code,
 * Charge Amount, Prepayment Amount) are found in ONE header row (or a two-row header), the first worksheet is read, there is no
 * stop/skip logic beyond blank Unit/Resident and TOTALS, a row can feed both sheets, and the COA Mapping carries a Suspense Charge Code.
 */

const CHARGES = 'ETL_FinCharges';
const PREPAY = 'ETL_FinPrePayments';
const MAX_HEADER_ROWS = 60;
const MAX_HEADER_COLS = 100;

export interface ChgPrepayColumns {
  unit: string;
  name: string;
  chargeCode: string;
  chargeAmount: string;
  prepayAmount: string;
}

interface HeaderMatch {
  /** Last header row; the first data row is `headerRow + 1`. */
  headerRow: number;
  unit: number;
  name: number;
  chargeCode: number;
  chargeAmount: number;
  prepayAmount: number;
  /** OneSite Delinquent and Prepaid: resident row then charge detail rows beneath it. */
  hierarchical?: boolean;
}

interface CoaEntry {
  voyager: string;
  subsidy: boolean;
  suspense: string;
}

/** OneSite exports split headers across lines inside a cell (e.g. "Bldg/\\nUnit"). */
function normHeaderLabel(s: string): string {
  return vbaTrim(s.replace(/\r?\n/g, ' ').replace(/\s+/g, ' '));
}

const eq = (a: string, b: string): boolean => normHeaderLabel(a).toLowerCase() === normHeaderLabel(b).toLowerCase();

function headerLike(cell: string, ...needles: string[]): boolean {
  const h = normHeaderLabel(cell).toLowerCase();
  return needles.some((n) => h === n || h.includes(n));
}

/** First line of a resident cell (name / phone / email stacked in one column). */
function residentNameFromCell(g: SheetGrid, r: number, c: number): string {
  return vbaTrim(trimmedText(g, r, c).split(/\r?\n/)[0] ?? '');
}

/** Source column names of the "Charges & Prepayments columns" mapping (ChgPrepay!P9:P13, looked up by their target in Q9:Q13). */
export function readChgPrepayColumns(ctx?: BuildContext): ChgPrepayColumns {
  const rows = ctx?.options?.mappings?.['chgprepay-columns'] ?? REALPAGE_MAPPING_SETS.find((s) => s.id === 'chgprepay-columns')!.defaults;
  const by = (target: string): string => vbaTrim(rows.find((r) => vbaTrim(r.target).toLowerCase() === target.toLowerCase())?.source ?? '');
  return { unit: by('Unit Code'), name: by('Resident Name'), chargeCode: by('Charge Code'), chargeAmount: by('Charge Amount'), prepayAmount: by('Prepayment Amount') };
}

/**
 * FindHeaderAndMapColumns: a header row (1..20) where all five source names are found (columns 1..100, case-insensitive exact);
 * otherwise a two-row header (cell, cell + " " + cell below, or cell + cell below).
 */
export function findChgPrepayHeaders(g: SheetGrid, cols: ChgPrepayColumns, allowTwoRowHeader = true): HeaderMatch | null {
  const names = [cols.unit, cols.name, cols.chargeCode, cols.chargeAmount, cols.prepayAmount];
  if (names.some((n) => n === '')) return null; // the macro can never reach colMap.Count = 5
  const value = (r: number, c: number): string => trimmedValue(g, r, c);

  const scan = (r: number, twoRow: boolean): number[] | null => {
    const found: number[] = new Array<number>(5).fill(0);
    for (let c = 1; c <= MAX_HEADER_COLS; c++) {
      const cell = value(r, c);
      const below = twoRow ? value(r + 1, c) : '';
      for (let k = 0; k < 5; k++) {
        if (found[k] !== 0) continue;
        if (eq(cell, names[k]) || (twoRow && (eq(`${cell} ${below}`, names[k]) || eq(cell + below, names[k])))) found[k] = c;
      }
    }
    return found.every((c) => c > 0) ? found : null;
  };

  const make = (headerRow: number, f: number[]): HeaderMatch => ({ headerRow, unit: f[0], name: f[1], chargeCode: f[2], chargeAmount: f[3], prepayAmount: f[4] });
  for (let r = 1; r <= MAX_HEADER_ROWS; r++) {
    const f = scan(r, false);
    if (f) return make(r, f);
  }
  if (allowTwoRowHeader) {
    for (let r = 1; r <= MAX_HEADER_ROWS - 1; r++) {
      const f = scan(r, true);
      if (f) return make(r + 1, f);
    }
  }
  return null;
}

/**
 * OneSite Rents "Delinquent and Prepaid": header row with Bldg/Unit, Code Description, Total Delinquent / Prepaid
 * (labels may span lines inside a cell). Wide exports place unit/name left and amounts under headings one column
 * right of where values appear on detail rows; flat exports list all five columns in one contiguous block.
 */
export function findOneSiteChgPrepayLayout(g: SheetGrid): HeaderMatch | null {
  for (let r = 1; r <= MAX_HEADER_ROWS; r++) {
    let unitCol = 0;
    let codeCol = 0;
    let delCol = 0;
    let prepCol = 0;
    for (let c = 1; c <= MAX_HEADER_COLS; c++) {
      const h = normHeaderLabel(trimmedText(g, r, c));
      if (h === '') continue;
      const low = h.toLowerCase();
      if (unitCol === 0 && headerLike(h, 'bldg/unit', 'bldg unit', 'unit')) unitCol = c;
      if (codeCol === 0 && (low.includes('code') && low.includes('description'))) codeCol = c;
      else if (codeCol === 0 && low === 'code description') codeCol = c;
      if (delCol === 0 && low.includes('delinquent')) delCol = c;
      if (prepCol === 0 && low.includes('prepaid')) prepCol = c;
    }
    if (unitCol === 0 || codeCol === 0 || delCol === 0) continue;

    let nameCol = 0;
    for (const rr of [r - 1, r, r + 1]) {
      if (rr < 1) continue;
      for (let c = Math.max(1, unitCol + 1); c < codeCol; c++) {
        if (headerLike(trimmedText(g, rr, c), 'name', 'resident')) {
          nameCol = c;
          break;
        }
      }
      if (nameCol !== 0) break;
    }
    if (nameCol === 0) nameCol = unitCol + 1;

    const wide = codeCol - unitCol >= 5;
    const chargeAmountCol = wide && delCol > 1 ? delCol - 1 : delCol;
    const prepayAmountCol = prepCol > 0 ? (wide && prepCol > 1 ? prepCol - 1 : prepCol) : prepCol;

    return {
      headerRow: r,
      unit: unitCol,
      name: nameCol,
      chargeCode: codeCol,
      chargeAmount: chargeAmountCol,
      prepayAmount: prepayAmountCol,
      hierarchical: wide,
    };
  }
  return null;
}

/** Flat exports list all mapped headers on one row; wide OneSite detail exports use resident + charge lines. */
export function resolveChgPrepayMatch(g: SheetGrid, cols: ChgPrepayColumns): HeaderMatch | null {
  return (
    findChgPrepayHeaders(g, cols, false) ??
    findOneSiteChgPrepayLayout(g) ??
    findChgPrepayHeaders(g, cols, true)
  );
}

function isResidentDepositAuditWorkbook(book: SourceBook, g: SheetGrid | null): boolean {
  if (book.sheetNames.some((n) => /totals by resident|resident deposit audit|deposit audit/i.test(n))) return true;
  if (!g) return false;
  for (let r = 1; r <= 5; r++) {
    const line = normHeaderLabel(trimmedText(g, r, 1)).toLowerCase();
    if (line.includes('resident deposit audit')) return true;
  }
  return false;
}

const CHGPREPAY_SHEET_HINTS = {
  bonus: [/delinquent/, /prepaid/, /aged receivable/, /ar aging/, /receivable/],
  penalty: [/^index$/i, /deposit audit/, /summary of gl/, /totals by gl/],
};

/** Scans every tab; picks the AR aging sheet with the strongest header match and the most data rows. */
export function resolveChgPrepaySheet(
  book: SourceBook,
  cols: ChgPrepayColumns,
): { grid: SheetGrid; match: HeaderMatch; sheetName: string } | null {
  const picked = pickBestWorksheet(book, (g, sheetName) => {
    const match = resolveChgPrepayMatch(g, cols);
    if (!match) return null;
    const flatRow = findChgPrepayHeaders(g, cols, false);
    let score = flatRow ? 100 : match.hierarchical ? 88 : 72;
    score += sheetNameScore(sheetName, CHGPREPAY_SHEET_HINTS);
    const dataRows = dataRowCountAfterHeader(g, match.headerRow, match.unit);
    score += Math.min(25, Math.floor(dataRows / 4));
    return { score, dataRows, detail: { match } };
  });
  if (!picked) return null;
  return { grid: picked.grid, match: picked.detail.match, sheetName: picked.sheetName };
}

/** LoadCOAMapping: Source Charge Code (case-insensitive) -> entry; a later row of the same code overwrites the earlier one. */
export function loadRealPageCoa(rows: CoaLite[] | undefined): Map<string, CoaEntry> {
  const dict = new Map<string, CoaEntry>();
  for (const r of rows ?? []) {
    const src = vbaTrim(r.source);
    if (src === '') continue;
    dict.set(src.toLowerCase(), { voyager: vbaTrim(r.voyager), subsidy: vbaTrim(r.subsidy ?? '').toUpperCase() === 'YES', suspense: vbaTrim(r.suspense ?? '') });
  }
  return dict;
}

/**
 * FormatPerson: unit + "Last" + "First" [+ the rest after the first name when it is longer than one letter]; spaces removed.
 * "Torres, Cristina A" -> "Torres Cristina"; "Torres, Cristina Ak" -> "TorresCristinaAk".
 */
export function formatPerson(unitCode: string, residentName: string): string {
  if (residentName === '') return unitCode;
  const pos = residentName.indexOf(',');
  if (pos < 0) return unitCode + residentName.replace(/ /g, '');
  const part1 = vbaTrim(residentName.slice(0, pos));
  const part2 = vbaTrim(residentName.slice(pos + 1));
  let result: string;
  if (part2 === '') result = part1;
  else {
    const sp = part2.indexOf(' ');
    if (sp >= 0) {
      const firstWord = vbaTrim(part2.slice(0, sp));
      const rest = vbaTrim(part2.slice(sp + 1));
      result = rest.length > 1 ? part1 + firstWord + rest : part1 + firstWord;
    } else result = part1 + part2;
  }
  return unitCode + result.replace(/ /g, '');
}

/** `IsNumeric(s) And CDbl(s) <> 0` */
function nonZero(s: string): number | null {
  if (s === '') return null;
  const n = parseVbaNumber(s);
  return n !== null && n !== 0 ? n : null;
}

export function buildChargesPrepayRealPage(books: SourceBook[], ctx?: BuildContext): EtlModuleResult {
  const charges = new EtlSheetBuilder(CHARGES, realPageTemplate(CHARGES));
  const prepay = new EtlSheetBuilder(PREPAY, realPageTemplate(PREPAY));
  const log: string[] = [];
  const issues: ErrorEntry[] = [];
  const result = (): EtlModuleResult => ({ tables: [charges.build(), prepay.build()], issues, log });
  const fail = (message: string, file = '') => {
    issues.push({ sheet: CHARGES, column: 'PROPERTY', row: 0, message, ...(file ? { file } : {}) });
    log.push(file ? `${file}: skipped (${message})` : message);
  };

  const goLive = parseGoLive(ctx?.options?.values?.['goLiveDate']);
  if (!goLive) {
    fail('Missing Go Live Date.');
    return result();
  }
  const postMonth = firstOfPreviousMonth(goLive); // POSTMONTH, and the DATE of subsidy charges
  const priorDay = dayBefore(goLive); // DATE of non-subsidy charges and of every prepayment
  const cols = readChgPrepayColumns(ctx);
  const coa = loadRealPageCoa(ctx?.options?.coa);
  if (coa.size === 0) log.push('The COA Mapping page is empty: every OFFSET will be the source charge code itself.');

  const agings = books.filter((b) => b.role === 'aging');
  if (agings.length === 0) log.push('No AR Aging report provided.');

  for (const book of agings) {
    const prop = resolveReportProperty(book.name, ctx, agings.length, CHARGES, log, issues);
    if (prop === null) continue;

    const resolved = resolveChgPrepaySheet(book, cols);
    const g = resolved?.grid ?? null;
    const match = resolved?.match ?? null;
    if (!g || !match) {
      const depositAudit = isResidentDepositAuditWorkbook(book, book.firstSheet());
      fail(
        depositAudit
          ? 'This file is a Resident Deposit Audit (deposits on hand), not an AR aging report. Use the Security Deposit module with this workbook (Totals by Resident sheet), or upload a RealPage "Delinquent and Prepaid" export for Charges & Prepayments.'
          : 'Could not find all mapped source columns in the report. Check the column names on the Source to Voyager Mapping page. For OneSite "Delinquent and Prepaid" exports, keep the default Bldg/Unit / Name / Code Description / Total Delinquent / Total Prepaid mapping.',
        book.name,
      );
      continue;
    }
    const lastRow = match.hierarchical
      ? Math.max(g.maxRow, g.lastRowInColumn(match.chargeCode), g.lastRowInColumn(match.unit))
      : g.lastRowInColumn(match.unit);
    if (lastRow <= match.headerRow) {
      fail('No data rows found in the report.', book.name);
      continue;
    }
    if (book.sheetNames.length > 1 && resolved) {
      log.push(`${book.name}: using worksheet "${resolved.sheetName}" (scanned ${book.sheetNames.length} tabs).`);
    }
    if (match.hierarchical) {
      log.push(`${book.name}: OneSite Delinquent and Prepaid layout detected (resident rows + charge detail lines).`);
    }

    let chargeNo = 1;
    let prepayNo = 1;
    let chargeRows = 0;
    let prepayRows = 0;
    const unmapped = new Set<string>();
    let currentUnit = '';
    let currentResident = '';

    const writeRow = (unit: string, resident: string, chargeKey: string, chargeAmount: string, prepayAmount: string): void => {
      if (unit === '' || resident === '') return;
      if (unit.toUpperCase() === 'TOTALS' || resident.toUpperCase() === 'TOTALS') return;
      if (chargeKey === '') return;

      const entry = coa.get(chargeKey.toLowerCase());
      const voyager = entry && entry.voyager !== '' ? entry.voyager : chargeKey;
      const subsidy = entry?.subsidy ?? false;
      const suspense = entry?.suspense ?? '';
      const person = stripToAlphanumeric(formatPerson(unit, resident));

      const charge = nonZero(chargeAmount);
      if (charge !== null && charge > 0) {
        charges.startRow(prop);
        charges.setRaw('TRANNUM', chargeNo++);
        charges.setString('PROPERTY', prop);
        charges.setString('PERSON', person);
        charges.setString('OFFSET', voyager);
        charges.setRaw('AMOUNT', charge);
        charges.setRaw('DATE', subsidy ? postMonth : priorDay);
        charges.setRaw('POSTMONTH', postMonth);
        charges.setString('NOTES', 'BEGINNING BALANCE');
        charges.setString('REF', subsidy ? ':HAP BEGINNING BALANCE' : 'BEGINNING BALANCE');
        chargeRows++;
        if (!entry && !unmapped.has(chargeKey.toLowerCase())) {
          unmapped.add(chargeKey.toLowerCase());
          issues.push({ sheet: CHARGES, column: 'OFFSET', row: charges.nextSheetRow - 1, file: book.name, message: `Charge Code "${chargeKey}" is not listed in COA Mapping: OFFSET is the source code.` });
        }
      }

      const prepaid = nonZero(prepayAmount);
      if (prepaid !== null) {
        prepay.startRow(prop);
        prepay.setRaw('Id', prepayNo++);
        prepay.setString('Property_Code', prop);
        prepay.setRaw('Date', priorDay);
        prepay.setRaw('Amount', Math.abs(prepaid));
        prepay.setRaw('POSTMONTH', postMonth);
        prepay.setString('Ext_Ref_Person_Id', person);
        prepay.setString('Notes', subsidy && suspense !== '' ? `:HAP - ${suspense} - Prepayment to Suspense` : 'Prepay Beginning Balance');
        prepay.setString('CheckNumber', 'PREPAY');
        prepay.setString('IsAutoApply', '0');
        prepayRows++;
      }
    };

    for (let r = match.headerRow + 1; r <= lastRow; r++) {
      const unitRaw = trimmedValue(g, r, match.unit);
      const chargeKey = trimmedValue(g, r, match.chargeCode);
      const chargeAmount = trimmedValue(g, r, match.chargeAmount);
      const prepayAmount = trimmedValue(g, r, match.prepayAmount);

      if (match.hierarchical) {
        if (unitRaw !== '') {
          currentUnit = unitWithoutBuilding(unitRaw);
          currentResident = residentNameFromCell(g, r, match.name);
        }
        if (chargeKey === '' || /^subtotals/i.test(chargeKey)) continue;
        writeRow(currentUnit, currentResident, chargeKey, chargeAmount, prepayAmount);
        continue;
      }

      const resident = trimmedValue(g, r, match.name);
      const unit = unitWithoutBuilding(unitRaw);
      if (unit === '' || resident === '') continue;
      writeRow(unit, resident, chargeKey, chargeAmount, prepayAmount);
    }
    log.push(`${book.name}: ${chargeRows} charge(s) and ${prepayRows} prepayment(s) for ${prop}.`);
  }
  return result();
}
