import { cleanTrim } from '../../utils/excel-common';
import {
  amountColumnsBothBlankOrZero,
  CP_COL_VOY_CURRENT,
  CP_DEST_START_ROW,
  CP_NUM_VOY_HDR,
  CP_YELLOW,
  findLastDataRow,
  findSheetWithHeaders,
  headerCandidateAt,
  headerMatches,
  isConfiguredHeaderRow,
  normalizeHeaderText,
  parseTenantLine,
  parseUnitLine,
  resolveAmountForRow,
  resolveVoyagerAmount,
  resolveVoyagerCurrentAmount,
  voyagerChargeCodeWithoutBrackets,
  voyagerRowIsNoise,
} from '../../utils/charge-prepay.helpers';
import { compareChargePrepay } from '../../utils/charge-prepay.compare';
import { readFilterMergedPath, pathExists } from '../../utils/filter-path.helpers';
import { MATCH_GREEN, MATCH_RED } from '../../utils/macro-colors';
import { WorksheetAdapter } from '../../utils/worksheet-adapter';
import { WorkbookRuntime } from '../workbook-runtime';

const SHEET_TARGET = 'Charge & Prepay';
const SHEET_FILTER = 'Filter';
const SHEET_CONFIG = 'Config';

function configMergedValue(ws: WorksheetAdapter, row: number, col: number): string {
  return normalizeHeaderText(String(ws.get(row, col) ?? ''));
}

function clearChargePrepayColumnBand(
  ws: WorksheetAdapter,
  topRow: number,
  bottomRow: number,
  firstCol: number,
  lastCol: number,
): void {
  for (let r = topRow; r <= bottomRow; r++) {
    for (let c = firstCol; c <= lastCol; c++) {
      ws.set(r, c, null);
      ws.clearInteriorCell(r, c);
    }
  }
}

function clearChargePrepayFromRow7(ws: WorksheetAdapter): void {
  const bottomRow = Math.max(ws.rowsCount, CP_DEST_START_ROW + 500);
  clearChargePrepayColumnBand(ws, CP_DEST_START_ROW, bottomRow, 1, 6);
  clearChargePrepayColumnBand(ws, CP_DEST_START_ROW, bottomRow, 8, 11);
  clearChargePrepayColumnBand(ws, CP_DEST_START_ROW, bottomRow, 13, 18);
  clearChargePrepayColumnBand(ws, CP_DEST_START_ROW, bottomRow, CP_COL_VOY_CURRENT, CP_COL_VOY_CURRENT);
}

export function clearChrgPrepayFilterData(runtime: WorkbookRuntime): void {
  const ws = runtime.getSheet(SHEET_FILTER);
  ws.setMergedRowValues(29, 'D', 'J', '');
  ws.setMergedRowValues(29, 'L', 'R', '');
}

export function clearChargePrepayData(runtime: WorkbookRuntime): void {
  const ws = runtime.getSheet(SHEET_TARGET);
  clearChargePrepayFromRow7(ws);
  ws.setMergedRowValues(1, 'B', 'C', '');
}

/** Remarks written by the tool (not typed by the user) — only these are overwritten on re-validation. */
const autoRemarks = new WeakMap<WorksheetAdapter, Map<string, string>>();

function writeAutoRemark(ws: WorksheetAdapter, r: number, c: number, text: string, fill: string): void {
  let tracked = autoRemarks.get(ws);
  if (!tracked) {
    tracked = new Map();
    autoRemarks.set(ws, tracked);
  }
  const key = `${r},${c}`;
  const current = cleanTrim(ws.get(r, c) ?? '');
  const previousAuto = tracked.get(key);
  // A remark the user typed over the generated one is kept.
  if (current !== '' && current !== previousAuto) {
    return;
  }
  if (text === '') {
    ws.set(r, c, null);
    ws.clearInteriorCell(r, c);
    tracked.delete(key);
    return;
  }
  ws.set(r, c, text);
  ws.setInterior(r, c, fill);
  tracked.set(key, text);
}

function setValidationCell(ws: WorksheetAdapter, r: number, c: number, isOk: boolean): void {
  ws.set(r, c, isOk);
  ws.setInterior(r, c, isOk ? MATCH_GREEN : MATCH_RED);
}

/**
 * Charge & Prepay matching (see charge-prepay.compare.ts): fills Tenant Name / Charge Code / Amount
 * checks (C:E), the Remark with the exact reason (F for source rows, R for Voyager-only rows) and
 * logs every comparison for debugging.
 */
function applyChargePrepayColumnValidations(wsT: WorksheetAdapter, wsCfg: WorksheetAdapter): void {
  const lastSrc = Math.max(wsT.lastUsedRowInCol(8), CP_DEST_START_ROW - 1);
  const lastVoy = Math.max(
    wsT.lastUsedRowInCol(13),
    wsT.lastUsedRowInCol(14),
    wsT.lastUsedRowInCol(16),
    wsT.lastUsedRowInCol(17),
    CP_DEST_START_ROW - 1,
  );
  const lastClear = Math.max(lastSrc, lastVoy);
  if (lastClear < CP_DEST_START_ROW) {
    return;
  }

  const comparison = compareChargePrepay(wsT, wsCfg);
  const bySourceRow = new Map(comparison.source.map((s) => [s.row, s]));
  const voyOnlyByRow = new Map(comparison.voyagerOnly.map((v) => [v.row, v]));

  for (let r = CP_DEST_START_ROW; r <= lastClear; r++) {
    const res = bySourceRow.get(r);
    if (!res) {
      for (let c = 3; c <= 5; c++) {
        wsT.set(r, c, null);
        wsT.clearInteriorCell(r, c);
      }
      writeAutoRemark(wsT, r, 6, '', CP_YELLOW);
    } else {
      setValidationCell(wsT, r, 3, res.tenantOk);
      setValidationCell(wsT, r, 4, res.chargeOk);
      setValidationCell(wsT, r, 5, res.amountOk);
      writeAutoRemark(wsT, r, 6, res.remark, MATCH_RED);
    }
    const voyOnly = voyOnlyByRow.get(r);
    writeAutoRemark(wsT, r, 18, voyOnly ? voyOnly.remark : '', CP_YELLOW);
  }

  // The result count must equal the discrepancies visible on the sheet.
  let sheetSourceFalse = 0;
  let sheetVoyagerOnly = 0;
  for (let r = CP_DEST_START_ROW; r <= lastClear; r++) {
    if (bySourceRow.has(r) && (wsT.get(r, 3) !== true || wsT.get(r, 4) !== true || wsT.get(r, 5) !== true)) {
      sheetSourceFalse += 1;
    }
    if (voyOnlyByRow.has(r) && cleanTrim(wsT.get(r, 18) ?? '') !== '') {
      sheetVoyagerOnly += 1;
    }
  }
  const sheetTotal = sheetSourceFalse + sheetVoyagerOnly;
  if (sheetTotal !== comparison.discrepancies) {
    console.warn(
      `[ChargePrepay] discrepancy count mismatch: computed ${comparison.discrepancies}, on sheet ${sheetTotal}`,
    );
  }
  console.info(
    `[ChargePrepay] ${comparison.source.length} source rows, ${comparison.source.length - sheetSourceFalse} matched, ` +
      `${sheetSourceFalse} mismatched, ${sheetVoyagerOnly} Voyager-only → ${sheetTotal} discrepancies ` +
      `(amount tolerance ${comparison.tolerance}).`,
  );
  // One line per validation row: units, tenants, receivable type, mapped code, amounts, result, reason.
  console.groupCollapsed(`[ChargePrepay] validation rows (${comparison.trace.length})`);
  console.table(comparison.trace);
  console.groupEnd();
  // Per-record trace (source record, matched Voyager rows, fields compared, reason). Enable "Verbose" in DevTools.
  for (const line of comparison.debug) {
    console.debug(`[ChargePrepay] ${line}`);
  }
}

/** Re-run the Charge & Prepay matching after grid edits (keeps user-typed remarks). */
export function refreshChargePrepayValidation(runtime: WorkbookRuntime): void {
  const wsT = runtime.tryGetSheet(SHEET_TARGET);
  const wsC = runtime.tryGetSheet(SHEET_CONFIG);
  if (!wsT || !wsC) {
    return;
  }
  applyChargePrepayColumnValidations(wsT, wsC);
}

function findSheetWithVoyagerHeaders(
  worksheets: WorksheetAdapter[],
  hdrs: string[],
): { ws: WorksheetAdapter; hdrRow: number; colMap: number[] } | null {
  let best: { ws: WorksheetAdapter; hdrRow: number; colMap: number[]; lastRow: number } | null = null;
  for (const ws of worksheets) {
    for (let r = 1; r <= 150; r++) {
      const order = hdrs.map((h, idx) => ({ idx, len: h.length })).sort((a, b) => b.len - a.len);
      const colMap = hdrs.map(() => 0);
      for (const { idx } of order) {
        if (hdrs[idx] === '') {
          continue;
        }
        for (let c = 1; c <= 256; c++) {
          if (colMap.includes(c)) {
            continue;
          }
          if (headerMatches(headerCandidateAt(ws, r, c), hdrs[idx])) {
            colMap[idx] = c;
            break;
          }
        }
      }
      if (colMap[0] === 0) {
        continue;
      }
      let rMax = r;
      for (let i = 0; i < CP_NUM_VOY_HDR; i++) {
        if (colMap[i] > 0) {
          rMax = Math.max(rMax, findLastDataRow(ws, r, colMap[i]));
        }
      }
      if (!best || rMax > best.lastRow) {
        best = { ws, hdrRow: r, colMap, lastRow: rMax };
      }
    }
  }
  return best ? { ws: best.ws, hdrRow: best.hdrRow, colMap: best.colMap } : null;
}

function pickVoyagerBannerBelowTenantHeader(
  srcWs: WorksheetAdapter,
  hdrRow: number,
  tenantCol: number,
): import('../../utils/worksheet-adapter').CellValue {
  for (let rr = hdrRow + 1; rr <= hdrRow + 45; rr++) {
    const v = srcWs.get(rr, tenantCol);
    const normT = normalizeHeaderText(String(v ?? ''));
    if (normT === '' || voyagerRowIsNoise(normT)) {
      continue;
    }
    if (parseTenantLine(normT) || parseUnitLine(normT)) {
      continue;
    }
    return v;
  }
  return srcWs.get(hdrRow + 1, tenantCol);
}

function importVoyagerSection(
  runtime: WorkbookRuntime,
  wsF: WorksheetAdapter,
  wsT: WorksheetAdapter,
): number {
  const path = readFilterMergedPath(runtime, wsF, 29, 'L');
  if (path === '') {
    return -1;
  }
  if (!pathExists(runtime, path) || !runtime.fs) {
    runtime.userMessage(`Voyager file not found (Filter L29):\n${path}`, 'exclamation');
    return -2;
  }
  const hdrs = ['Tenant', 'Charge Code', 'Charge Amount', 'Pre-payments', 'Suspense'];
  const wbV = runtime.fs.openWorkbook(path);
  const found = findSheetWithVoyagerHeaders(wbV.worksheets(), hdrs);
  if (!found) {
    wbV.close();
    runtime.userMessage('Voyager: could not find a Tenant column.', 'exclamation');
    return -2;
  }
  const { ws: srcWs, hdrRow, colMap } = found;
  wsT.setMergedRowValues(1, 'B', 'C', pickVoyagerBannerBelowTenantHeader(srcWs, hdrRow, colMap[0]));

  const lastDataRow = findLastDataRow(srcWs, hdrRow, colMap[0]);
  // "Current Owed" column of the Voyager report (header spans up to three rows).
  let colCurrentOwed = 0;
  // The two header lines ("Current" / "Owed") may sit just above or on the detected header row, so
  // every two-line window around it is tried.
  for (let c = 1; c <= 256 && colCurrentOwed === 0; c++) {
    if (colMap.includes(c)) {
      continue;
    }
    for (let top = Math.max(1, hdrRow - 2); top <= hdrRow + 1; top++) {
      const text = normalizeHeaderText(
        `${normalizeHeaderText(srcWs.getText(top, c))} ${normalizeHeaderText(srcWs.getText(top + 1, c))}`,
      );
      if (/^current\s*owed$/i.test(text)) {
        colCurrentOwed = c;
        break;
      }
    }
  }
  let curCode = '';
  let curName = '';
  let n = 0;
  for (let r = hdrRow + 1; r <= lastDataRow; r++) {
    const normT = normalizeHeaderText(String(srcWs.get(r, colMap[0]) ?? ''));
    if (voyagerRowIsNoise(normT)) {
      continue;
    }
    const tenantParsed = parseTenantLine(normT);
    if (tenantParsed) {
      curCode = tenantParsed.code;
      curName = tenantParsed.name;
      continue;
    }
    const unitPart = parseUnitLine(normT);
    if (unitPart) {
      if (curName === '' && curCode === '') {
        continue;
      }
      // The client A/R Aging "Balance" is what is still owed, so it is compared with what Voyager
      // still shows as owed on the line: Current Owed (prepayments / suspense for credits). The
      // original "Charge Amount" (full amount ever charged) is only used when the Voyager report
      // has no Current Owed column. Lines with nothing owed are not receivables and are skipped,
      // just like zero-balance lines of the source report.
      const vCurrent = resolveVoyagerCurrentAmount(srcWs, r, colCurrentOwed, colMap);
      const vAmt = colCurrentOwed > 0 ? vCurrent : resolveVoyagerAmount(srcWs, r, colMap);
      if (colCurrentOwed > 0 && (vCurrent === null || vCurrent === 0)) {
        continue;
      }
      n += 1;
      const destRow = CP_DEST_START_ROW + n - 1;
      wsT.set(destRow, 13, unitPart);
      wsT.set(destRow, 14, curName);
      wsT.set(destRow, 15, curCode);
      if (colMap[1] > 0) {
        wsT.set(destRow, 16, voyagerChargeCodeWithoutBrackets(srcWs.get(r, colMap[1])));
      }
      if (vAmt !== null) {
        wsT.set(destRow, 17, vAmt);
      }
      // Display column (report): same outstanding amount, shown as "Voyager Current Amount".
      if (vCurrent !== null) {
        wsT.set(destRow, CP_COL_VOY_CURRENT, vCurrent);
      }
    }
  }
  wbV.close();
  return n;
}

export function importChargeAndPrepay(runtime: WorkbookRuntime): void {
  const wsF = runtime.getSheet(SHEET_FILTER);
  const wsC = runtime.getSheet(SHEET_CONFIG);
  const wsT = runtime.getSheet(SHEET_TARGET);
  const path = readFilterMergedPath(runtime, wsF, 29, 'D');

  if (path === '') {
    runtime.userMessage("No source file path in 'Filter' sheet (D29).", 'exclamation');
    return;
  }
  if (!pathExists(runtime, path) || !runtime.fs) {
    runtime.userMessage(`File not found:\n${path}`, 'exclamation');
    return;
  }

  const hdrs = [
    configMergedValue(wsC, 38, 2),
    configMergedValue(wsC, 39, 2),
    configMergedValue(wsC, 40, 2),
    configMergedValue(wsC, 41, 2),
    configMergedValue(wsC, 42, 2),
  ];
  if (hdrs.slice(0, 4).every((h) => h === '')) {
    runtime.userMessage('Config sheet header names (B38:B41) are empty.', 'exclamation');
    return;
  }

  const wbSrc = runtime.fs.openWorkbook(path);
  const found = findSheetWithHeaders(wbSrc.worksheets(), hdrs);
  if (!found) {
    wbSrc.close();
    runtime.userMessage('Could not find all configured column headers in the source file.', 'exclamation');
    return;
  }
  const { ws: srcWs, hdrRow, colMap } = found;
  const lastDataRow = findLastDataRow(srcWs, hdrRow, colMap[0]);
  if (lastDataRow <= hdrRow) {
    wbSrc.close();
    runtime.userMessage('No data rows found below the header row.', 'info');
    return;
  }

  clearChargePrepayFromRow7(wsT);
  let n = 0;
  for (let r = hdrRow + 1; r <= lastDataRow; r++) {
    if (isConfiguredHeaderRow(srcWs, r, colMap, hdrs)) {
      continue;
    }
    if (amountColumnsBothBlankOrZero(srcWs, r, colMap)) {
      continue;
    }
    n += 1;
    const destRow = CP_DEST_START_ROW + n - 1;
    wsT.setCol(destRow, 'H', srcWs.get(r, colMap[0]));
    wsT.setCol(destRow, 'I', srcWs.get(r, colMap[1]));
    wsT.setCol(destRow, 'J', srcWs.get(r, colMap[2]));
    wsT.setCol(destRow, 'K', resolveAmountForRow(srcWs, r, colMap));
  }
  wbSrc.close();

  importVoyagerSection(runtime, wsF, wsT);

  for (let i = 0; i < n; i++) {
    const destRow = CP_DEST_START_ROW + i;
    wsT.set(destRow, 1, wsT.get(destRow, 8));
    wsT.set(destRow, 2, wsT.get(destRow, 9));
  }

  applyChargePrepayColumnValidations(wsT, wsC);
  runtime.notify('Charge & Prepayment Validation populated successfully.', 'info');
}
