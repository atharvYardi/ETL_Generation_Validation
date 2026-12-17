import { cleanTrim, strCompare } from './excel-common';
import { personNamesMatch } from './person-name.helpers';
import { WorksheetAdapter } from './worksheet-adapter';

export const CP_NUM_HDR = 5;
export const CP_NUM_VOY_HDR = 5;
export const CP_MAX_HEADER_SCAN_ROWS = 150;
export const CP_MAX_SOURCE_COLS = 256;
export const CP_DEST_START_ROW = 7;
export const CP_REMARK_VOYAGER_ONLY =
  'Exists in Voyager Report, Missing or Mismatched in Source Report';
export const CP_YELLOW = '#FFF9C4';

export function normalizeHeaderText(s: string): string {
  let t = s.replace(/\r\n/g, ' ').replace(/\n/g, ' ').replace(/\r/g, ' ');
  t = t.replace(/\u00a0/g, ' ');
  while (t.includes('  ')) {
    t = t.replace(/  /g, ' ');
  }
  return t.trim();
}

export function cellDisplayNormalized(ws: WorksheetAdapter, r: number, c: number): string {
  return normalizeHeaderText(ws.getText(r, c));
}

export function headerCandidateAt(ws: WorksheetAdapter, r: number, c: number): string {
  const p1 = cellDisplayNormalized(ws, r, c);
  const p2 = r < ws.rowsCount ? cellDisplayNormalized(ws, r + 1, c) : '';
  const p3 = r + 1 < ws.rowsCount ? cellDisplayNormalized(ws, r + 2, c) : '';
  return normalizeHeaderText(`${p1} ${p2} ${p3}`);
}

export function headerMatches(candidate: string, wanted: string): boolean {
  if (wanted === '') {
    return false;
  }
  if (strCompare(candidate, wanted)) {
    return true;
  }
  if (candidate.toLowerCase().includes(wanted.toLowerCase())) {
    return true;
  }
  if (wanted.toLowerCase().includes(candidate.toLowerCase()) && candidate.length >= 3) {
    return true;
  }
  if (wanted.toLowerCase() === 'pre-payments') {
    const tight = candidate.toLowerCase().replace(/\s/g, '');
    if (tight.includes('pre-payments') || tight.includes('prepayments')) {
      return true;
    }
  }
  return false;
}

function columnAlreadyTaken(c: number, colMap: number[]): boolean {
  return colMap.includes(c);
}

function allMapped(colMap: number[], hdrs: string[]): boolean {
  for (let i = 0; i < hdrs.length; i++) {
    if (hdrs[i] !== '' && colMap[i] === 0) {
      return false;
    }
  }
  return true;
}

export function findSheetWithHeaders(
  worksheets: WorksheetAdapter[],
  hdrs: string[],
): { ws: WorksheetAdapter; hdrRow: number; colMap: number[] } | null {
  for (const ws of worksheets) {
    for (let r = 1; r <= CP_MAX_HEADER_SCAN_ROWS; r++) {
      const order = hdrs.map((h, idx) => ({ idx, len: h.length })).sort((a, b) => b.len - a.len);
      const colMap = hdrs.map(() => 0);
      for (const { idx } of order) {
        if (hdrs[idx] === '') {
          continue;
        }
        for (let c = 1; c <= CP_MAX_SOURCE_COLS; c++) {
          if (columnAlreadyTaken(c, colMap)) {
            continue;
          }
          const cand = headerCandidateAt(ws, r, c);
          if (headerMatches(cand, hdrs[idx])) {
            colMap[idx] = c;
            break;
          }
        }
      }
      if (allMapped(colMap, hdrs)) {
        return { ws, hdrRow: r, colMap };
      }
    }
  }
  return null;
}

export function findLastDataRow(ws: WorksheetAdapter, hdrRow: number, keyCol: number): number {
  let lastUsed = ws.lastUsedRowInCol(keyCol);
  if (lastUsed < hdrRow + 1) {
    lastUsed = hdrRow + 1;
  }
  for (let r = lastUsed; r >= hdrRow + 1; r--) {
    if (cleanTrim(ws.get(r, keyCol) ?? '') !== '') {
      return r;
    }
  }
  return hdrRow;
}

export function parseAmountPreserveSign(v: unknown): number | null {
  if (v === null || v === undefined) {
    return null;
  }
  if (typeof v === 'number' && !Number.isNaN(v)) {
    return v;
  }
  let s = cleanTrim(v);
  if (s === '') {
    return null;
  }
  let bracketNeg = false;
  if (s.startsWith('(') && s.endsWith(')')) {
    bracketNeg = true;
    s = cleanTrim(s.slice(1, -1));
  }
  s = s.replace(/,/g, '').replace(/\$/g, '').replace(/\u00a0/g, '');
  if (s === '' || Number.isNaN(Number(s))) {
    return null;
  }
  let d = Number(s);
  if (bracketNeg) {
    d = -Math.abs(d);
  }
  return d;
}

export function isBlankOrZeroAmount(v: unknown): boolean {
  const d = parseAmountPreserveSign(v);
  return d === null || d === 0;
}

export function resolveAmountForRow(
  ws: WorksheetAdapter,
  r: number,
  colMap: number[],
): number {
  const v41 = ws.get(r, colMap[3]);
  if (!isBlankOrZeroAmount(v41)) {
    return parseAmountPreserveSign(v41) ?? 0;
  }
  if (colMap[4] > 0) {
    const v42 = ws.get(r, colMap[4]);
    if (!isBlankOrZeroAmount(v42)) {
      return parseAmountPreserveSign(v42) ?? 0;
    }
  }
  return 0;
}

export function isConfiguredHeaderRow(
  ws: WorksheetAdapter,
  r: number,
  colMap: number[],
  hdrs: string[],
): boolean {
  let need = 0;
  let got = 0;
  for (let i = 0; i < hdrs.length; i++) {
    if (hdrs[i] === '') {
      continue;
    }
    need += 1;
    let t = cellDisplayNormalized(ws, r, colMap[i]);
    if (t === '') {
      t = normalizeHeaderText(String(ws.get(r, colMap[i]) ?? ''));
    }
    if (strCompare(t, hdrs[i])) {
      got += 1;
    }
  }
  return need > 0 && got === need;
}

export function amountColumnsBothBlankOrZero(
  ws: WorksheetAdapter,
  r: number,
  colMap: number[],
): boolean {
  const b41 = isBlankOrZeroAmount(ws.get(r, colMap[3]));
  const b42 = colMap[4] > 0 ? isBlankOrZeroAmount(ws.get(r, colMap[4])) : true;
  return b41 && b42;
}

export function tenantNamesMatchFuzzy(sourceName: string, voyName: string): boolean {
  return personNamesMatch(sourceName, voyName);
}

export function normalizeChargeCompareText(s: string): string {
  let t = cleanTrim(s).toLowerCase().replace(/\r|\n/g, '').replace(/\u00a0/g, '');
  while (t.includes('  ')) {
    t = t.replace(/  /g, ' ');
  }
  return t.trim();
}

/** Letters / digits only, lower case: "Late Fee", "LATE-FEE" and "latefee" agree. */
function compactChargeKey(s: string): string {
  return cleanTrim(s).toLowerCase().replace(/[^a-z0-9]/g, '');
}

/**
 * Receivable types that mean the same thing as the Voyager charge codes below, even when the Config
 * mapping (M:O) lists a shorter code. Only consulted in addition to the Config mapping.
 */
const CP_CHARGE_ALIASES: Record<string, string[]> = {
  latecharge: ['late', 'latefee'],
  latefee: ['late', 'latefee'],
  unappliedpayment: ['prepay', 'prepayment'],
  rent: ['rent'],
};

export function chargePrepayChargesMatch(
  sourceJ: string,
  voyP: string,
  wsCfg: WorksheetAdapter,
): boolean {
  const sj = cleanTrim(sourceJ);
  const vp = cleanTrim(voyP);
  if (sj === '' && vp === '') {
    return true;
  }
  if (sj === '' || vp === '') {
    return false;
  }
  let sawSourceInMap = false;
  const lastR = wsCfg.lastUsedRowInCol(13);
  for (let rr = 1; rr <= lastR; rr++) {
    const cellSrc = cleanTrim(wsCfg.get(rr, 13) ?? '');
    if (cellSrc === '') {
      continue;
    }
    if (!strCompare(normalizeChargeCompareText(cellSrc), normalizeChargeCompareText(sj))) {
      continue;
    }
    sawSourceInMap = true;
    const cellVoy = cleanTrim(wsCfg.get(rr, 15) ?? '');
    if (cellVoy !== '' && strCompare(normalizeChargeCompareText(cellVoy), normalizeChargeCompareText(vp))) {
      return true;
    }
  }
  // Same business meaning, different spelling of the Voyager code ("late" vs "LATEFEE").
  const aliases = CP_CHARGE_ALIASES[compactChargeKey(sj)];
  if (aliases?.includes(compactChargeKey(vp))) {
    return true;
  }
  if (sawSourceInMap) {
    return false;
  }
  return strCompare(normalizeChargeCompareText(sj), normalizeChargeCompareText(vp));
}

export function amountsMatchForValidation(srcAmt: unknown, voyAmt: unknown): boolean {
  if ((srcAmt === null || srcAmt === undefined || srcAmt === '') && (voyAmt === null || voyAmt === undefined || voyAmt === '')) {
    return true;
  }
  const d1 = parseAmountPreserveSign(srcAmt);
  const d2 = parseAmountPreserveSign(voyAmt);
  if (d1 === null && d2 === null) {
    return true;
  }
  if (d1 === null || d2 === null) {
    return false;
  }
  return Math.abs(d1 - d2) < 0.005;
}

export function parseTenantLine(s: string): { code: string; name: string } | null {
  const t = cleanTrim(s);
  if (t.length < 5 || !t.startsWith('(')) {
    return null;
  }
  const closePos = t.indexOf(')');
  if (closePos < 3) {
    return null;
  }
  const codeOut = cleanTrim(t.slice(1, closePos));
  const nameOut = cleanTrim(t.slice(closePos + 1));
  if (codeOut === '' || nameOut === '') {
    return null;
  }
  return { code: codeOut, name: nameOut };
}

export function parseUnitLine(s: string): string | null {
  const parts = cleanTrim(s).split(' - ');
  if (parts.length < 3) {
    return null;
  }
  const unitOut = cleanTrim(parts[1]);
  return unitOut !== '' ? unitOut : null;
}

export function voyagerRowIsNoise(normTenantCol: string): boolean {
  if (normTenantCol === '') {
    return true;
  }
  if (strCompare(normTenantCol, 'Tenant') || strCompare(normTenantCol, 'Total')) {
    return true;
  }
  if (normTenantCol.length >= 5 && normTenantCol.slice(0, 5).toLowerCase() === 'total') {
    return true;
  }
  return false;
}

export function voyagerChargeCodeWithoutBrackets(v: unknown): string {
  if (v === null || v === undefined) {
    return '';
  }
  return cleanTrim(String(v).replace(/[()[\]]/g, ''));
}

/** Sheet column (S) holding the Voyager "Current" amount shown in the Client Validation Report only. */
export const CP_COL_VOY_CURRENT = 19;

/**
 * Voyager "Current" amount of a receivable line, for display only (never used by the validation):
 * Current Owed when it has a value, otherwise the prepayment / suspense amount of the line
 * (credits sit in those columns), otherwise 0 when Current Owed exists but is zero.
 */
export function resolveVoyagerCurrentAmount(
  ws: WorksheetAdapter,
  r: number,
  currentCol: number,
  colMap: number[],
): number | null {
  const current = currentCol > 0 ? parseAmountPreserveSign(ws.get(r, currentCol)) : null;
  if (current !== null && current !== 0) {
    return current;
  }
  for (const idx of [3, 4]) {
    if (colMap[idx] > 0) {
      const v = ws.get(r, colMap[idx]);
      if (!isBlankOrZeroAmount(v)) {
        return parseAmountPreserveSign(v);
      }
    }
  }
  return current;
}

export function resolveVoyagerAmount(ws: WorksheetAdapter, r: number, colMap: number[]): number | null {
  for (const idx of [2, 3, 4]) {
    if (colMap[idx] > 0) {
      const v = ws.get(r, colMap[idx]);
      if (!isBlankOrZeroAmount(v)) {
        return parseAmountPreserveSign(v);
      }
    }
  }
  return null;
}
