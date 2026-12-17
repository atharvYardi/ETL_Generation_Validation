import {
  cleanTrim,
  colLetterToIndex,
  EXCEL_GREEN_RGB,
  EXCEL_RED_RGB,
  strCompare,
  vbaLike,
  vbaVal,
  worksheetTrim,
} from '../../utils/excel-common';
import {
  normalizeBostonPostUnitKey,
  normalizePersonNameForCompare,
  normalizePersonNameForCompareDropMiddleInitials,
} from '../../utils/tenant-name.helpers';
import { CellValue, WorksheetAdapter } from '../../utils/worksheet-adapter';
import { WorkbookRuntime } from '../workbook-runtime';

const SEC_DEP_SOURCE_UNIT_HEADERS = [
  'Unit Number',
  'Unit',
  'Bldg/Unit',
  'Apt#',
  'Unit#',
] as const;

const SEC_DEP_SOURCE_RESIDENT_HEADERS = [
  'Resident Name',
  'Name',
  'Household Name',
  'Resident Household Name',
] as const;

export function normalizeUnitValue(rawVal: string): string {
  let s = rawVal.trim();
  const pDash = s.indexOf('-');
  if (pDash > 0) {
    s = s.slice(pDash + 1);
    const pSpace = s.indexOf(' ');
    if (pSpace > 0) {
      s = s.slice(0, pSpace);
    }
  }
  return s.trim();
}

export function normalizeHeaderForCompare(txt: unknown): string {
  let s = String(txt ?? '');
  s = s.replace(/\r/g, ' ');
  s = s.replace(/\n/g, ' ');
  s = s.replace(/\u000a/g, ' ');
  s = s.replace(/\u000d/g, ' ');
  s = worksheetTrim(s);
  return s.toLowerCase();
}

export function normalizeHeaderText(txt: unknown): string {
  let s = String(txt ?? '');
  s = s.replace(/\r/g, ' ');
  s = s.replace(/\n/g, ' ');
  s = worksheetTrim(s);
  return s.toLowerCase();
}

function secDepSourceUnitHeaderCandidates(): readonly string[] {
  return SEC_DEP_SOURCE_UNIT_HEADERS;
}

function secDepSourceResidentHeaderCandidates(): readonly string[] {
  return SEC_DEP_SOURCE_RESIDENT_HEADERS;
}

export function secDepConfigMatchesHeader(normCfg: string, normHdr: string): boolean {
  if (normCfg.length === 0 || normHdr.length === 0) {
    return false;
  }
  if (vbaLike(`*${normCfg}*`, normHdr)) {
    return true;
  }
  if (vbaLike('*deposits*on hand*', normHdr) || vbaLike('*deposit*on hand*', normHdr)) {
    const allowed = new Set([
      'unit deposit',
      'pet deposit',
      'other deposits',
      'security deposit',
      'deposits on hand',
      'deposit on hand',
      'deposits',
      'on hand',
    ]);
    if (allowed.has(normCfg)) {
      return true;
    }
  }
  return false;
}

export function secDepCombinedHeaderAt(
  ws: WorksheetAdapter,
  headerRow: number,
  c: number,
): string {
  const top = cleanTrim(ws.get(headerRow, c));
  const bottom = cleanTrim(ws.get(headerRow + 1, c));
  return normalizeHeaderForCompare(`${top} ${bottom}`);
}

export function secDepFallbackDepositColumns(
  ws: WorksheetAdapter,
  headerRow: number,
  depositCols: Map<number, string>,
): void {
  const lastCol = ws.lastColInRow(headerRow);
  for (let c = 1; c <= lastCol; c++) {
    const normHdr = secDepCombinedHeaderAt(ws, headerRow, c);
    if (vbaLike('*deposits*on hand*', normHdr) || vbaLike('*deposit*on hand*', normHdr)) {
      if (!depositCols.has(c)) {
        depositCols.set(c, 'Deposits On Hand');
      }
      return;
    }
  }
}

export function secDepFindResidentNameColumn(ws: WorksheetAdapter, headerRow: number): number {
  const lastCol = ws.lastColInRow(headerRow);
  for (let c = 1; c <= lastCol; c++) {
    if (strCompare(cleanTrim(ws.get(headerRow, c)), 'Resident')) {
      const subH = normalizeHeaderText(ws.get(headerRow + 1, c));
      if (subH !== 'code') {
        return c;
      }
    }
  }
  return 0;
}

export function findHeaderRowByExact(
  ws: WorksheetAdapter,
  arr: readonly string[],
  startRow: number,
  endRow: number,
): number {
  for (let r = startRow; r <= endRow; r++) {
    const lastCol = ws.lastColInRow(r);
    for (let c = 1; c <= lastCol; c++) {
      const cellVal = cleanTrim(ws.get(r, c));
      for (const candidate of arr) {
        if (strCompare(cellVal, cleanTrim(candidate))) {
          return r;
        }
      }
    }
  }
  return 0;
}

export function findHeaderColumnByExact(
  ws: WorksheetAdapter,
  headerRow: number,
  arr: readonly string[],
): number {
  const lastCol = ws.lastColInRow(headerRow);
  for (let c = 1; c <= lastCol; c++) {
    const cellVal = cleanTrim(ws.get(headerRow, c));
    for (const candidate of arr) {
      if (strCompare(cellVal, cleanTrim(candidate))) {
        return c;
      }
    }
  }
  return 0;
}

export function findHeaderColumnMulti(
  ws: WorksheetAdapter,
  r: number,
  mustHave: string,
  mustNotHave: string,
): number {
  for (let c = 1; c <= 60; c++) {
    const hdr = normalizeHeaderText(
      `${cleanTrim(ws.get(r, c))} ${cleanTrim(ws.get(r + 1, c))}`,
    );
    if (vbaLike(`*${mustHave}*`, hdr)) {
      if (mustNotHave === '' || !vbaLike(`*${mustNotHave}*`, hdr)) {
        return c;
      }
    }
  }
  return 0;
}

export function isDataRow(ws: WorksheetAdapter, r: number, unitCol: number): boolean {
  const v = ws.getText(r, unitCol).trim().toLowerCase();
  if (v === '') {
    return false;
  }
  if (vbaLike('*apt*', v)) {
    return false;
  }
  if (vbaLike('*unit*', v)) {
    return false;
  }
  if (vbaLike('total*', v)) {
    return false;
  }
  if (vbaLike('*total*', v)) {
    return false;
  }
  return true;
}

export function normalizeSourceName(nm: string, dropMiddleInitial: boolean): string {
  nm = worksheetTrim(nm);
  const parts = nm.split(',');
  if (parts.length < 2) {
    return nm.toUpperCase();
  }

  const lastName = parts[0].trim();
  const firstPart = parts[1].trim();
  const words = firstPart.split(' ');
  let firstName = words[0] ?? '';

  if (words.length >= 2) {
    if (dropMiddleInitial) {
      if (words[1].length > 1) {
        firstName = `${firstName} ${words[1]}`;
      }
    } else {
      firstName = `${firstName} ${words[1]}`;
    }
  }

  return `${firstName} ${lastName}`.toUpperCase();
}

export function normalizeVoyagerName(nm: string): string {
  let s = nm.trim();
  const p = s.indexOf('(');
  if (p > 0) {
    s = s.slice(0, p).trim();
  }
  return s.toUpperCase();
}

/** Keys used to link source (Last, First) names to Voyager (First Last) for T-code lookup. */
export function secDepNameMatchKeys(
  rawName: string,
  _platformId: WorkbookRuntime['platformId'],
): string[] {
  const keys = new Set<string>();
  const canon = normalizePersonNameForCompare(rawName);
  const canonDrop = normalizePersonNameForCompareDropMiddleInitials(rawName);
  if (canon) {
    keys.add(canon);
  }
  if (canonDrop) {
    keys.add(canonDrop);
  }
  return [...keys].filter((k) => k.length > 0);
}

function secDepAmountsEqual(a: number, b: number): boolean {
  return Math.round(a * 100) === Math.round(b * 100);
}

export function secDepLookupVoyagerTCode(
  dictVoyager: Map<string, CellValue>,
  srcName: string,
  srcUnit: string,
  platformId: WorkbookRuntime['platformId'],
  unitKeyFn: (u: string) => string,
): CellValue | undefined {
  const u = unitKeyFn(srcUnit);
  for (const nk of secDepNameMatchKeys(srcName, platformId)) {
    const hit = dictVoyager.get(`${nk}|${u}`);
    if (hit !== undefined) {
      return hit;
    }
  }
  return undefined;
}

function firstWorksheet(wb: Map<string, WorksheetAdapter>): WorksheetAdapter {
  const first = wb.values().next().value as WorksheetAdapter;
  return first;
}

function usedRangeLastRow(ws: WorksheetAdapter): number {
  const bounds = ws.usedRangeBounds();
  return bounds?.r2 ?? ws.findLastUsedRow();
}

/** Boston Post Deposits On Hand — two-row header block (SecDep_Filter.IsDepositHeader). */
export function isDepositHeader(ws: WorksheetAdapter, r: number): boolean {
  for (let c = 1; c <= 60; c++) {
    const hdr = normalizeHeaderText(
      `${cleanTrim(ws.get(r, c))} ${cleanTrim(ws.get(r + 1, c))}`,
    );
    if (
      vbaLike('*person*name*', hdr) ||
      vbaLike('*apt*id*nbr*', hdr) ||
      vbaLike('*balance*', hdr)
    ) {
      return true;
    }
  }
  return false;
}

/** Align apt ids for name+unit match (Boston Post source "1" vs Voyager "01"). */
function secDepUnitMatchKey(unit: string, platformId: WorkbookRuntime['platformId']): string {
  if (platformId === 'bostonpost') {
    return normalizeBostonPostUnitKey(unit);
  }
  return cleanTrim(unit);
}

function secDepClearDerivedValidationCells(wsTgt: WorksheetAdapter, lastRow: number): void {
  const colA = 1;
  const colB = colLetterToIndex('B');
  const colC = colLetterToIndex('C');
  const colD = colLetterToIndex('D');
  const colE = colLetterToIndex('E');
  const colK = colLetterToIndex('K');
  for (let r = 7; r <= lastRow; r++) {
    wsTgt.set(r, colK, null);
    wsTgt.set(r, colB, null);
    wsTgt.set(r, colC, null);
    wsTgt.set(r, colD, null);
    wsTgt.set(r, colE, null);
    wsTgt.clearInterior({ r1: r, c1: colA, r2: r, c2: colE });
  }
}

function secDepMatchValidateAndTotals(
  runtime: WorkbookRuntime,
  wsTgt: WorksheetAdapter,
  options: { showSuccessMessage?: boolean } = {},
): void {
  const colH = colLetterToIndex('H');
  const colI = colLetterToIndex('I');
  const colJ = colLetterToIndex('J');
  const colK = colLetterToIndex('K');
  const colM = colLetterToIndex('M');
  const colN = colLetterToIndex('N');
  const colO = colLetterToIndex('O');
  const colP = colLetterToIndex('P');
  const unitKey = (u: string) => secDepUnitMatchKey(u, runtime.platformId);

  const lastBandRow = Math.max(
    wsTgt.lastUsedRowInCol(colH),
    wsTgt.lastUsedRowInCol(colI),
    wsTgt.lastUsedRowInCol(colM),
    wsTgt.lastUsedRowInCol(colO),
    7,
  );
  secDepClearDerivedValidationCells(wsTgt, lastBandRow);

  const dictVoyager = new Map<string, CellValue>();
  let lastTgtRow = wsTgt.lastUsedRowInCol(colO);
  for (let r = 7; r <= lastTgtRow; r++) {
    const voyName = cleanTrim(wsTgt.get(r, colO));
    const voyUnit = cleanTrim(wsTgt.get(r, colM));
    if (voyName !== '' && voyUnit !== '') {
      const resCode = wsTgt.get(r, colN);
      for (const nk of secDepNameMatchKeys(voyName, runtime.platformId)) {
        const dictKey = `${nk}|${unitKey(voyUnit)}`;
        if (!dictVoyager.has(dictKey)) {
          dictVoyager.set(dictKey, resCode);
        }
      }
    }
  }

  lastTgtRow = Math.max(wsTgt.lastUsedRowInCol(colI), wsTgt.lastUsedRowInCol(colH));
  for (let r = 7; r <= lastTgtRow; r++) {
    const srcName = cleanTrim(wsTgt.get(r, colI));
    const srcUnit = cleanTrim(wsTgt.get(r, colH));
    if (srcName === '' || srcUnit === '') {
      continue;
    }

    const tCode = secDepLookupVoyagerTCode(
      dictVoyager,
      srcName,
      srcUnit,
      runtime.platformId,
      unitKey,
    );
    wsTgt.set(r, colK, tCode ?? null);
  }

  const dictResCodeToName = new Map<string, string>();
  lastTgtRow = wsTgt.lastUsedRowInCol(colN);
  for (let r = 7; r <= lastTgtRow; r++) {
    const code = cleanTrim(wsTgt.get(r, colN));
    if (code !== '' && !dictResCodeToName.has(code)) {
      dictResCodeToName.set(code, cleanTrim(wsTgt.get(r, colO)));
    }
  }

  const colA = 1;
  const colB = colLetterToIndex('B');
  lastTgtRow = wsTgt.lastUsedRowInCol(colH);
  for (let r = 7; r <= lastTgtRow; r++) {
    wsTgt.set(r, colA, wsTgt.get(r, colH));
    const tCode = cleanTrim(wsTgt.get(r, colK));
    if (tCode !== '' && dictResCodeToName.has(tCode)) {
      wsTgt.set(r, colB, dictResCodeToName.get(tCode)!);
    } else {
      wsTgt.set(r, colB, null);
    }
  }

  const dictDepositByResCode = new Map<string, number>();
  let lastCheckRow = wsTgt.lastUsedRowInCol(colN);
  for (let r = 7; r <= lastCheckRow; r++) {
    const code = cleanTrim(wsTgt.get(r, colN));
    if (code !== '' && !dictDepositByResCode.has(code)) {
      dictDepositByResCode.set(code, vbaVal(wsTgt.get(r, colP)));
    }
  }

  lastCheckRow = wsTgt.lastUsedRowInCol(colA);
  const colC = colLetterToIndex('C');
  const colD = colLetterToIndex('D');
  const colE = colLetterToIndex('E');

  for (let r = 7; r <= lastCheckRow; r++) {
    if (cleanTrim(wsTgt.get(r, colA)) === '') {
      wsTgt.set(r, colC, null);
      wsTgt.set(r, colD, null);
      wsTgt.set(r, colE, null);
      wsTgt.clearInterior({ r1: r, c1: colC, r2: r, c2: colE });
      continue;
    }

    const hasVoyagerName = cleanTrim(wsTgt.get(r, colB)) !== '';
    wsTgt.set(r, colC, hasVoyagerName);
    wsTgt.setInteriorColor(r, colC, hasVoyagerName ? EXCEL_GREEN_RGB : EXCEL_RED_RGB);
    wsTgt.set(r, colD, hasVoyagerName);
    wsTgt.setInteriorColor(r, colD, hasVoyagerName ? EXCEL_GREEN_RGB : EXCEL_RED_RGB);

    let depositMatch = false;
    const tCode = cleanTrim(wsTgt.get(r, colK));
    if (tCode !== '') {
      const depSource = vbaVal(wsTgt.get(r, colJ));
      if (dictDepositByResCode.has(tCode)) {
        const depVoyager = dictDepositByResCode.get(tCode)!;
        if (secDepAmountsEqual(depSource, depVoyager)) {
          depositMatch = true;
        }
      }
    }
    wsTgt.set(r, colE, depositMatch);
    wsTgt.setInteriorColor(r, colE, depositMatch ? EXCEL_GREEN_RGB : EXCEL_RED_RGB);
  }

  let totalSourceDeposit = 0;
  let totalVoyagerDeposit = 0;
  lastCheckRow = wsTgt.lastUsedRowInCol(colA);
  for (let r = 7; r <= lastCheckRow; r++) {
    if (cleanTrim(wsTgt.get(r, colA)) !== '') {
      totalSourceDeposit += vbaVal(wsTgt.get(r, colJ));
      totalVoyagerDeposit += vbaVal(wsTgt.get(r, colP));
    }
  }

  wsTgt.set(2, colB, totalSourceDeposit);
  wsTgt.set(3, colB, totalVoyagerDeposit);

  if (options.showSuccessMessage !== false) {
    runtime.userMessage('Security Deposit data validated successfully.', 'info');
  }
}

/** Recompute T-code, validation TRUE/FALSE, and totals after grid edits (Source / Voyager columns). */
export function refreshSecurityDepositValidation(runtime: WorkbookRuntime): void {
  const wsTgt = runtime.tryGetSheet('Security Deposit');
  if (!wsTgt || wsTgt.lastUsedRowInCol(colLetterToIndex('H')) < 7) {
    return;
  }
  secDepMatchValidateAndTotals(runtime, wsTgt, { showSuccessMessage: false });
}

async function pullSecurityDepositBostonPost(runtime: WorkbookRuntime): Promise<void> {
  const wsFilter = runtime.getSheet('Filter');
  const wsTgt = runtime.getSheet('Security Deposit');
  const wsConfig = runtime.getSheet('Config');

  clearSecdepAllData(runtime, false);

  let destRow = 7;

  const filePath = cleanTrim(wsFilter.get(26, colLetterToIndex('D')));
  if (filePath === '' || !runtime.resolveUpload(filePath)) {
    runtime.userMessage('Invalid or missing Deposits On Hand report path.', 'exclamation');
    return;
  }

  const filePath2 = cleanTrim(wsFilter.get(26, colLetterToIndex('L')));
  if (filePath2 === '' || !runtime.resolveUpload(filePath2)) {
    runtime.userMessage('Invalid or missing Voyager Security Deposit Activity report path.', 'exclamation');
    return;
  }

  const dictAllowedTypes = new Set<string>();
  const cfgLastRow = wsConfig.lastUsedRowInCol(colLetterToIndex('J'));
  for (let r = 2; r <= cfgLastRow; r++) {
    const t = cleanTrim(wsConfig.get(r, colLetterToIndex('J')));
    if (t) {
      dictAllowedTypes.add(t.toUpperCase());
    }
  }
  const hasTypeFilter = dictAllowedTypes.size > 0;

  const wbSrc = await runtime.openWorkbookFromPath(filePath);
  if (!wbSrc) {
    return;
  }
  const wsSrc = firstWorksheet(wbSrc);
  const lastRow = usedRangeLastRow(wsSrc);

  let headerRow = 0;
  let colUnit = 0;
  let colName = 0;
  let colBal = 0;
  let colDepType = 0;

  for (let r = 1; r <= lastRow - 1; r++) {
    if (!isDepositHeader(wsSrc, r)) {
      continue;
    }
    headerRow = r;
    colUnit = findHeaderColumnMulti(wsSrc, r, 'apt', '');
    colName = findHeaderColumnMulti(wsSrc, r, 'person name', '');
    colBal = findHeaderColumnMulti(wsSrc, r, 'balance', 'date');
    colDepType = findHeaderColumnMulti(wsSrc, r, 'deposit type', '');
    break;
  }

  if (headerRow === 0 || colUnit === 0 || colName === 0 || colBal === 0) {
    runtime.userMessage('Required headers not found in Deposits On Hand report.', 'critical');
    return;
  }

  const dict = new Map<string, number>();

  for (let r = headerRow + 2; r <= lastRow; r++) {
    if (!isDataRow(wsSrc, r, colUnit)) {
      continue;
    }
    if (hasTypeFilter && colDepType > 0) {
      const dt = cleanTrim(wsSrc.get(r, colDepType)).toUpperCase();
      if (!dictAllowedTypes.has(dt)) {
        continue;
      }
    }

    const unitVal = wsSrc.getText(r, colUnit).trim();
    const nameVal = cleanTrim(wsSrc.get(r, colName));
    const balVal = vbaVal(wsSrc.get(r, colBal));
    const dictKey = `${nameVal}|${unitVal}`;
    dict.set(dictKey, (dict.get(dictKey) ?? 0) + balVal);
  }

  const colH = colLetterToIndex('H');
  const colI = colLetterToIndex('I');
  const colJ = colLetterToIndex('J');

  for (const [k, amount] of dict) {
    const parts = k.split('|');
    wsTgt.set(destRow, colH, parts[1] ?? '');
    wsTgt.set(destRow, colI, parts[0] ?? '');
    wsTgt.set(destRow, colJ, amount);
    destRow++;
  }

  destRow = 7;

  const wbSrc2 = await runtime.openWorkbookFromPath(filePath2);
  if (!wbSrc2) {
    return;
  }
  const wsSrc2 = firstWorksheet(wbSrc2);

  let headerText = '';
  const bounds2 = wsSrc2.usedRangeBounds();
  const colCount = bounds2 ? bounds2.c2 : wsSrc2.lastColInRow(2);
  for (let c = 1; c <= colCount; c++) {
    if (cleanTrim(wsSrc2.get(2, c)) !== '') {
      headerText = cleanTrim(wsSrc2.get(2, c));
      break;
    }
  }
  wsTgt.set(1, colLetterToIndex('B'), headerText);

  const lastRow2 = usedRangeLastRow(wsSrc2);
  let headerRow2 = 0;
  let colUnit2 = 0;
  let colResCode = 0;
  let colResident = 0;
  let colDeposit = 0;

  for (let r = 1; r <= lastRow2; r++) {
    colUnit2 = findHeaderColumnMulti(wsSrc2, r, 'unit', '');
    colResCode = findHeaderColumnMulti(wsSrc2, r, 'resident code', '');
    colResident = findHeaderColumnMulti(wsSrc2, r, 'resident', 'code');
    colDeposit = findHeaderColumnMulti(wsSrc2, r, 'deposits on hand', '');
    if (colUnit2 > 0 && colResCode > 0 && colResident > 0 && colDeposit > 0) {
      headerRow2 = r;
      break;
    }
  }

  if (headerRow2 === 0) {
    runtime.userMessage('Required headers not found in Resident Deposit report.', 'critical');
    return;
  }

  const colM = colLetterToIndex('M');
  const colN = colLetterToIndex('N');
  const colO = colLetterToIndex('O');
  const colP = colLetterToIndex('P');

  for (let r = headerRow2 + 1; r <= lastRow2; r++) {
    if (cleanTrim(wsSrc2.get(r, colUnit2)) !== '') {
      wsTgt.set(destRow, colM, wsSrc2.getText(r, colUnit2).trim());
      wsTgt.set(destRow, colN, cleanTrim(wsSrc2.get(r, colResCode)));
      wsTgt.set(destRow, colO, cleanTrim(wsSrc2.get(r, colResident)));
      wsTgt.set(destRow, colP, vbaVal(wsSrc2.get(r, colDeposit)));
      destRow++;
    }
  }

  secDepMatchValidateAndTotals(runtime, wsTgt);
}

export async function pullSecurityDepositFromReport(runtime: WorkbookRuntime): Promise<void> {
  if (runtime.platformId === 'bostonpost') {
    await pullSecurityDepositBostonPost(runtime);
    return;
  }

  const wsFilter = runtime.getSheet('Filter');
  const wsTgt = runtime.getSheet('Security Deposit');
  const wsConfig = runtime.getSheet('Config');

  clearSecdepAllData(runtime, false);

  let destRow = 7;

  const filePath = cleanTrim(wsFilter.get(26, colLetterToIndex('D')));
  if (filePath === '' || !runtime.resolveUpload(filePath)) {
    runtime.userMessage('Invalid or missing Deposits On Hand report path.', 'exclamation');
    return;
  }

  const filePath2 = cleanTrim(wsFilter.get(26, colLetterToIndex('L')));
  if (filePath2 === '' || !runtime.resolveUpload(filePath2)) {
    runtime.userMessage('Invalid or missing Voyager Security Deposit Activity report path.', 'exclamation');
    return;
  }

  const wbSrc = await runtime.openWorkbookFromPath(filePath);
  if (!wbSrc) {
    return;
  }
  const wsSrc = firstWorksheet(wbSrc);

  let lastRow = usedRangeLastRow(wsSrc);

  const headerRow = findHeaderRowByExact(wsSrc, secDepSourceUnitHeaderCandidates(), 1, 20);
  if (headerRow === 0) {
    runtime.userMessage(
      'Header row not found in source Deposits report (no Unit header matched).',
      'critical',
    );
    return;
  }

  let colUnit = findHeaderColumnByExact(wsSrc, headerRow, secDepSourceUnitHeaderCandidates());
  let colName = findHeaderColumnByExact(wsSrc, headerRow, secDepSourceResidentHeaderCandidates());
  if (colName === 0) {
    colName = secDepFindResidentNameColumn(wsSrc, headerRow);
  }

  if (colUnit === 0 || colName === 0) {
    runtime.userMessage(
      'Required source headers (Unit / Resident Name) not found. Must exactly match one of the defined names.',
      'critical',
    );
    return;
  }

  const depositCols = new Map<number, string>();
  const cfgLastRow = wsConfig.lastUsedRowInCol(colLetterToIndex('J'));

  for (let r = 2; r <= cfgLastRow; r++) {
    const depHdr = cleanTrim(wsConfig.get(r, colLetterToIndex('J')));
    if (depHdr === '') {
      continue;
    }
    const normCfg = normalizeHeaderForCompare(depHdr);
    const srcLastCol = wsSrc.lastColInRow(headerRow);
    for (let c = 1; c <= srcLastCol; c++) {
      const normHdr = secDepCombinedHeaderAt(wsSrc, headerRow, c);
      if (secDepConfigMatchesHeader(normCfg, normHdr)) {
        if (!depositCols.has(c)) {
          depositCols.set(c, depHdr);
        }
        break;
      }
    }
  }

  if (depositCols.size === 0) {
    secDepFallbackDepositColumns(wsSrc, headerRow, depositCols);
  }

  if (depositCols.size === 0) {
    runtime.userMessage('No deposit column match with Config.', 'critical');
    return;
  }

  const dict = new Map<string, number>();

  for (let r = headerRow + 1; r <= lastRow; r++) {
    if (!isDataRow(wsSrc, r, colUnit)) {
      continue;
    }

    const unitVal = normalizeUnitValue(wsSrc.getText(r, colUnit));
    const nameVal = cleanTrim(wsSrc.get(r, colName));
    let balVal = 0;
    for (const dc of depositCols.keys()) {
      balVal += vbaVal(wsSrc.get(r, dc));
    }

    if (balVal !== 0) {
      const dictKey = `${nameVal}|${unitVal}`;
      dict.set(dictKey, (dict.get(dictKey) ?? 0) + balVal);
    }
  }

  const colH = colLetterToIndex('H');
  const colI = colLetterToIndex('I');
  const colJ = colLetterToIndex('J');

  for (const [k, amount] of dict) {
    const parts = k.split('|');
    wsTgt.set(destRow, colH, parts[1] ?? '');
    wsTgt.set(destRow, colI, parts[0] ?? '');
    wsTgt.set(destRow, colJ, amount);
    destRow++;
  }

  destRow = 7;

  const wbSrc2 = await runtime.openWorkbookFromPath(filePath2);
  if (!wbSrc2) {
    return;
  }
  const wsSrc2 = firstWorksheet(wbSrc2);

  let headerText = '';
  const bounds2 = wsSrc2.usedRangeBounds();
  const colCount = bounds2 ? bounds2.c2 : wsSrc2.lastColInRow(2);
  for (let c = 1; c <= colCount; c++) {
    if (cleanTrim(wsSrc2.get(2, c)) !== '') {
      headerText = cleanTrim(wsSrc2.get(2, c));
      break;
    }
  }
  wsTgt.set(1, colLetterToIndex('B'), headerText);

  lastRow = usedRangeLastRow(wsSrc2);

  let headerRow2 = 0;
  let colUnit2 = 0;
  let colResident = 0;
  let colResCode = 0;
  let colDeposit = 0;

  for (let r = 1; r <= lastRow; r++) {
    colUnit2 = findHeaderColumnMulti(wsSrc2, r, 'unit', '');
    if (colUnit2 === 0) {
      continue;
    }

    colResident = findHeaderColumnMulti(wsSrc2, r, 'name', '');
    if (colResident === 0) {
      colResident = findHeaderColumnMulti(wsSrc2, r, 'resident', 'code');
    }
    if (colResident === 0) {
      continue;
    }

    colResCode = findHeaderColumnMulti(wsSrc2, r, 'resident code', '');
    if (colResCode === 0) {
      colResCode = findHeaderColumnMulti(wsSrc2, r, 'id', '');
    }
    if (colResCode === 0) {
      continue;
    }

    colDeposit = findHeaderColumnMulti(wsSrc2, r, 'deposits on hand', '');
    if (colDeposit === 0) {
      colDeposit = findHeaderColumnMulti(wsSrc2, r, 'deposit paid in', '');
    }
    if (colDeposit === 0) {
      colDeposit = findHeaderColumnMulti(wsSrc2, r, 'required deposit', '');
    }
    if (colDeposit === 0) {
      continue;
    }

    headerRow2 = r;
    break;
  }

  if (headerRow2 === 0) {
    runtime.userMessage('Required headers not found in Resident Deposit report.', 'critical');
    return;
  }

  const colM = colLetterToIndex('M');
  const colN = colLetterToIndex('N');
  const colO = colLetterToIndex('O');
  const colP = colLetterToIndex('P');

  for (let r = headerRow2 + 1; r <= lastRow; r++) {
    if (cleanTrim(wsSrc2.get(r, colUnit2)) !== '') {
      wsTgt.set(destRow, colM, wsSrc2.getText(r, colUnit2).trim());
      wsTgt.set(destRow, colN, cleanTrim(wsSrc2.get(r, colResCode)));
      wsTgt.set(destRow, colO, cleanTrim(wsSrc2.get(r, colResident)));
      wsTgt.set(destRow, colP, vbaVal(wsSrc2.get(r, colDeposit)));
      destRow++;
    }
  }

  secDepMatchValidateAndTotals(runtime, wsTgt);
}

export function clearSecdepAllData(runtime: WorkbookRuntime, _showMsg = true): void {
  const ws = runtime.getSheet('Security Deposit');

  for (let i = 1; i <= 3; i++) {
    ws.clearContents({ r1: i, c1: colLetterToIndex('B'), r2: i, c2: colLetterToIndex('C') });
  }

  let lastRow = ws.lastUsedRowInCol(colLetterToIndex('H'));
  if (lastRow < 7) {
    lastRow = 7;
  }

  const ranges = [
    { r1: 7, c1: 1, r2: lastRow, c2: 6 },
    { r1: 7, c1: colLetterToIndex('H'), r2: lastRow, c2: colLetterToIndex('K') },
    { r1: 7, c1: colLetterToIndex('M'), r2: lastRow, c2: colLetterToIndex('P') },
  ];

  for (const range of ranges) {
    ws.clearContents(range);
    ws.clearInterior(range);
  }
}

export function clearSecDepFilterData(runtime: WorkbookRuntime): void {
  const ws = runtime.getSheet('Filter');
  ws.fillRangeValues(26, colLetterToIndex('D'), 26, colLetterToIndex('J'), '');
  ws.fillRangeValues(26, colLetterToIndex('L'), 26, colLetterToIndex('R'), '');
}
