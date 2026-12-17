import {
  cleanTrim,
  colLetterToIndex,
  findHeaderColumn,
  findHeaderRowDynamic,
} from '../../utils/excel-common';
import { readFilterPath, pathExists } from '../../utils/filter-path.helpers';
import { MATCH_GREEN, MATCH_RED } from '../../utils/macro-colors';
import { normalizeBostonPostUnitKey, normalizeTenantNameRR } from '../../utils/tenant-name.helpers';
import { WorksheetAdapter } from '../../utils/worksheet-adapter';
import { WorkbookRuntime } from '../workbook-runtime';
import { applyLeaseRentSubsidyComparison, clearLeaseRentSubsidyBlock } from './lease-rent-subsidy.macro';
import { cleanUnitCode } from './unit-filter.macro';
import {
  alignVoyagerRowsToSourceOrder,
  applyLeaseChargeSummary,
  dedupeBlankPlaceholderSourceRows,
  dedupeVoyagerVacantVsOccupant,
  findRowByText,
  leaseChargeAmountIncluded,
  parseLeaseChargeAmount,
  recomputeLeaseChargeMatchColumns,
  voyagerChargeCodeForConfig,
} from './lease-charges.helpers';

const SHEET_LEASE = 'Lease Charges';
const SHEET_FILTER = 'Filter';
const SHEET_CONFIG = 'Config';
const REMARK_50059 =
  'This lease charge is not applicable for this 50059 tenant, hence not imported in Voyager.';

type LeaseColEntry = { colRR: number; colName: string; chargeCode: string; applySSN: boolean };

/** RealPage Config A21:A35; Boston Post LeaseCharges.bas uses A27:A35. */
function leaseChargeConfigRowSpan(runtime: WorkbookRuntime): { from: number; to: number } {
  if (runtime.platformId === 'bostonpost') {
    return { from: 27, to: 35 };
  }
  return { from: 21, to: 35 };
}

export function clearLcFilterData(runtime: WorkbookRuntime): void {
  const ws = runtime.getSheet(SHEET_FILTER);
  ws.setMergedRowValues(20, 'D', 'J', '');
  ws.setMergedRowValues(23, 'D', 'J', '');
  ws.setMergedRowValues(20, 'L', 'R', '');
}

export function clearLeaseChargesValidation(runtime: WorkbookRuntime, showMsg = true): void {
  const wsVal = runtime.getSheet(SHEET_LEASE);
  for (let i = 1; i <= 3; i++) {
    wsVal.setMergedRowValues(i, 'C', 'D', '');
  }
  let lastRow = 7;
  for (let c = 1; c <= 17; c++) {
    lastRow = Math.max(lastRow, wsVal.lastUsedRowInCol(c));
  }
  for (let col = 1; col <= 17; col++) {
    if (col === 8 || col === 13) {
      continue;
    }
    for (let row = 7; row <= lastRow; row++) {
      wsVal.set(row, col, null);
      wsVal.clearInteriorCell(row, col);
    }
  }
  const zCol = colLetterToIndex('Z');
  for (let row = 7; row <= wsVal.rowsCount; row++) {
    wsVal.set(row, zCol, null);
  }
  for (let row = 6; row <= wsVal.rowsCount; row++) {
    for (const letter of ['S', 'T', 'U', 'V', 'W']) {
      wsVal.setCol(row, letter, null);
    }
  }
  clearLeaseRentSubsidyBlock(wsVal);
  if (showMsg) {
    runtime.notify('Lease Charges sheet cleared successfully.', 'info');
  }
}

function parseTenantKey(tenantName: string): string {
  let tenantLast = tenantName;
  let tenantFirst = '';
  const commaPos = tenantName.indexOf(',');
  if (commaPos > 0) {
    tenantLast = cleanTrim(tenantName.slice(0, commaPos));
    tenantFirst = cleanTrim(tenantName.slice(commaPos + 1));
  }
  let cleanedFirst = tenantFirst;
  const parts = cleanedFirst.split(' ');
  if (parts.length > 1) {
    const lastPart = parts[parts.length - 1];
    if (lastPart.length === 1 || /^[A-Za-z]\.$/.test(lastPart)) {
      cleanedFirst = parts.slice(0, -1).join(' ');
    }
  }
  return `${tenantLast.toLowerCase()}|${cleanedFirst.toLowerCase()}`;
}

export function runLeaseChargesValidation(runtime: WorkbookRuntime): void {
  const wsLease = runtime.getSheet(SHEET_LEASE);
  const wsFilter = runtime.getSheet(SHEET_FILTER);
  const wsConfig = runtime.getSheet(SHEET_CONFIG);

  const filePathRentRoll = readFilterPath(runtime, wsFilter, 20, 'D');
  const filePathSSN = readFilterPath(runtime, wsFilter, 23, 'D');

  if (!pathExists(runtime, filePathRentRoll)) {
    runtime.userMessage('Invalid or missing Rent Roll file path.', 'exclamation');
    return;
  }
  const hasSSN = filePathSSN !== '' && pathExists(runtime, filePathSSN);
  if (!runtime.fs) {
    runtime.userMessage('Upload the Rent Roll and related reports before running Lease Charges validation.', 'exclamation');
    return;
  }

  const wbRentRoll = runtime.fs.openWorkbook(filePathRentRoll);
  const wsRentRoll = wbRentRoll.worksheets()[0];

  const unitHeader = cleanTrim(wsConfig.getCol(3, 'B') ?? '');
  const tenantHeader = cleanTrim(wsConfig.getCol(4, 'B') ?? '');
  const colUnitRR = findHeaderColumn(wsRentRoll, unitHeader);
  const colTenantRR = findHeaderColumn(wsRentRoll, tenantHeader);
  const headerRowRR = findHeaderRowDynamic(wsRentRoll, [unitHeader]);

  if (colUnitRR === 0 || colTenantRR === 0 || headerRowRR === 0) {
    runtime.userMessage('Unable to locate Unit or Tenant column in Rent Roll.', 'critical');
    wbRentRoll.close();
    return;
  }

  const dictSSN = new Set<string>();
  const headerRowPivot = 3;
  let useSSN = hasSSN;
  if (hasSSN) {
    const wbSSN = runtime.fs.openWorkbook(filePathSSN);
    const wsPivot = wbSSN.getSheet('Pivot');
    if (!wsPivot) {
      runtime.notify('SSN file or Pivot sheet not found. Proceeding without SSN logic.', 'info');
      useSSN = false;
    } else {
      const typeResCol = findHeaderColumn(wsPivot, 'Type of Resident', headerRowPivot);
      const firstNameCol = findHeaderColumn(wsPivot, 'First Name', headerRowPivot);
      const lastNameCol = findHeaderColumn(wsPivot, 'Last Name', headerRowPivot);
      if (typeResCol === 0 || firstNameCol === 0 || lastNameCol === 0) {
        useSSN = false;
      } else {
        const lastRowPivot = wsPivot.lastUsedRowInCol(lastNameCol);
        for (let i = headerRowPivot + 1; i <= lastRowPivot; i++) {
          if (cleanTrim(wsPivot.get(i, typeResCol) ?? '') === 'Head of household') {
            const keyName = `${cleanTrim(wsPivot.get(i, lastNameCol) ?? '').toLowerCase()}|${cleanTrim(wsPivot.get(i, firstNameCol) ?? '').toLowerCase()}`;
            dictSSN.add(keyName);
          }
        }
      }
    }
    wbSSN.close();
  }

  clearLeaseChargesValidation(runtime, false);
  for (let r = 7; r <= wsLease.rowsCount; r++) {
    wsLease.setCol(r, 'M', null);
  }
  let destRow = 7;

  const leaseCols: LeaseColEntry[] = [];
  const { from: cfgFrom, to: cfgTo } = leaseChargeConfigRowSpan(runtime);
  for (let r = cfgFrom; r <= cfgTo; r++) {
    const colName = cleanTrim(wsConfig.get(r, 1) ?? '');
    const chargeCode = cleanTrim(wsConfig.get(r, 2) ?? '');
    const applySSN = cleanTrim(wsConfig.get(r, 3) ?? '').toLowerCase() === 'yes';
    if (colName !== '') {
      const colRR = findHeaderColumn(wsRentRoll, colName, headerRowRR);
      if (colRR > 0) {
        leaseCols.push({ colRR, colName, chargeCode, applySSN });
      }
    }
  }

  const lastRowRR = wsRentRoll.lastUsedRowInCol(colTenantRR);
  for (let i = headerRowRR + 1; i <= lastRowRR; i++) {
    const tenantName = cleanTrim(wsRentRoll.get(i, colTenantRR) ?? '');
    const unitCode = cleanUnitCode(cleanTrim(wsRentRoll.get(i, colUnitRR) ?? ''));
    if (tenantName === '' || unitCode === '') {
      continue;
    }
    const keyName = parseTenantKey(tenantName);
    const isVacantRow = tenantName.toLowerCase().includes('vacant');
    const tenantOut = isVacantRow ? 'VACANT' : normalizeTenantNameRR(tenantName);

    if (isVacantRow) {
      wsLease.setCol(destRow, 'I', unitCode);
      wsLease.setCol(destRow, 'J', tenantOut);
      wsLease.setCol(destRow, 'K', '');
      wsLease.setCol(destRow, 'L', 0);
      wsLease.setCol(destRow, 'M', null);
      destRow += 1;
    } else {
      let wroteChargeRow = false;
      let anyNonZeroCharge = false;
      for (const ch of leaseCols) {
        const amt = wsRentRoll.get(i, ch.colRR);
        if (leaseChargeAmountIncluded(amt)) {
          anyNonZeroCharge = true;
          let mark50059 = false;
          if (useSSN && dictSSN.has(keyName) && !ch.applySSN) {
            mark50059 = true;
          }
          const amtOut = parseLeaseChargeAmount(amt) ?? amt;
          wsLease.setCol(destRow, 'I', unitCode);
          wsLease.setCol(destRow, 'J', tenantOut);
          wsLease.setCol(destRow, 'K', ch.colName);
          wsLease.setCol(destRow, 'L', amtOut);
          wsLease.setCol(destRow, 'M', mark50059 ? REMARK_50059 : null);
          destRow += 1;
          wroteChargeRow = true;
        }
      }
      if (!wroteChargeRow && !anyNonZeroCharge) {
        wsLease.setCol(destRow, 'I', unitCode);
        wsLease.setCol(destRow, 'J', tenantOut);
        wsLease.setCol(destRow, 'K', '');
        wsLease.setCol(destRow, 'L', 0);
        wsLease.setCol(destRow, 'M', null);
        destRow += 1;
      }
    }
  }

  destRow = dedupeBlankPlaceholderSourceRows(wsLease, destRow);

  let destRowVoy = 7;
  const voyagerPath = readFilterPath(runtime, wsFilter, 20, 'L');
  if (pathExists(runtime, voyagerPath)) {
    const wbVoy = runtime.fs.openWorkbook(voyagerPath);
    const wsVoy = wbVoy.worksheets()[0];
    wsLease.setCol(1, 'C', wsVoy.get(2, 1));

    const colVUnit = findHeaderColumn(wsVoy, 'Unit');
    const colVName = findHeaderColumn(wsVoy, 'Name');
    const colVCharge = findHeaderColumn(wsVoy, 'Charge');
    const colVAmt = findHeaderColumn(wsVoy, 'Amount');

    if (colVUnit === 0 || colVName === 0 || colVCharge === 0 || colVAmt === 0) {
      runtime.userMessage('Required columns not found in Voyager report.', 'critical');
    } else {
      for (let r = 7; r <= wsLease.rowsCount; r++) {
        wsLease.setCol(r, 'Z', null);
      }
      const summaryRow = findRowByText(wsVoy, 'Summary Groups');
      const lastRowVoy =
        summaryRow > 0 ? summaryRow - 4 : wsVoy.lastUsedRowInCol(colVCharge);
      let currentUnit = '';
      let currentName = '';
      for (let iVoy = 7; iVoy <= lastRowVoy; iVoy++) {
        if (cleanTrim(wsVoy.get(iVoy, colVUnit) ?? '') !== '') {
          currentUnit = cleanTrim(wsVoy.get(iVoy, colVUnit) ?? '');
        }
        if (cleanTrim(wsVoy.get(iVoy, colVName) ?? '') !== '') {
          currentName = cleanTrim(wsVoy.get(iVoy, colVName) ?? '');
        }
        const vCharge = cleanTrim(wsVoy.get(iVoy, colVCharge) ?? '');
        const vAmt = wsVoy.get(iVoy, colVAmt);
        // Total / Grand Total / Subtotal / summary rows are never lease charges.
        const isTotalRow = /\btotal\b/i.test(vCharge) || /^\s*(grand\s+)?(sub\s*)?total\b/i.test(currentName);
        if (!isTotalRow && vAmt !== '' && vAmt !== null) {
          wsLease.setCol(destRowVoy, 'N', currentUnit);
          wsLease.setCol(destRowVoy, 'O', currentName);
          wsLease.setCol(destRowVoy, 'P', vCharge);
          wsLease.setCol(destRowVoy, 'Q', parseLeaseChargeAmount(vAmt) ?? vAmt);
          destRowVoy += 1;
        }
      }
    }
    wbVoy.close();
  } else {
    runtime.userMessage('Voyager report path is missing or invalid.', 'exclamation');
  }

  wbRentRoll.close();

  if (destRow > 7) {
    wsLease.sortRowsByColumn(7, destRow - 1, colLetterToIndex('I'), 9, 13, true);
    for (let r = 7; r < destRow; r++) {
      wsLease.setCol(r, 'A', wsLease.getCol(r, 'I'));
      wsLease.setCol(r, 'G', wsLease.getCol(r, 'M'));
      wsLease.setCol(r, 'M', null);
    }
  }

  if (destRowVoy > 7) {
    wsLease.sortRowsByColumn(7, destRowVoy - 1, colLetterToIndex('N'), 14, 17, true);
    destRowVoy = dedupeVoyagerVacantVsOccupant(wsLease, destRowVoy);
  }

  const lastSrcRow = destRow - 1;
  for (let r = 7; r <= lastSrcRow; r++) {
    let mappedVoyCharge = '';
    const srcK = cleanTrim(wsLease.getCol(r, 'K') ?? '');
    for (const ch of leaseCols) {
      if (srcK === ch.colName) {
        mappedVoyCharge = voyagerChargeCodeForConfig(ch.colName, ch.chargeCode);
        break;
      }
    }
    wsLease.setCol(r, 'Z', mappedVoyCharge);
  }

  if (destRowVoy > 7 && lastSrcRow >= 7) {
    const unitKey =
      runtime.platformId === 'bostonpost'
        ? normalizeBostonPostUnitKey
        : (u: unknown) => cleanTrim(String(u ?? ''));
    destRowVoy = alignVoyagerRowsToSourceOrder(wsLease, lastSrcRow, destRowVoy, unitKey);
  }

  if (lastSrcRow >= 7) {
    refreshLeaseChargesValidationFormulas(runtime);
  }

  runtime.notify('Lease Charges validation populated successfully.', 'info');
}

/** Re-apply match formulas after inline grid edits (Source / Voyager columns). */
export function refreshLeaseChargesValidationFormulas(runtime: WorkbookRuntime): void {
  const wsLease = runtime.getSheet(SHEET_LEASE);
  const lastSrcRow = wsLease.lastUsedRowInCol(colLetterToIndex('A'));
  if (lastSrcRow < 7) {
    return;
  }
  const unitKey =
    runtime.platformId === 'bostonpost'
      ? normalizeBostonPostUnitKey
      : (u: unknown) => cleanTrim(String(u ?? ''));
  let destRowVoy = wsLease.lastUsedRowInCol(colLetterToIndex('N'));
  if (destRowVoy < 7) {
    destRowVoy = 7;
  } else {
    destRowVoy += 1;
  }
  destRowVoy = alignVoyagerRowsToSourceOrder(wsLease, lastSrcRow, destRowVoy, unitKey);
  const lastVoyRow = Math.max(7, destRowVoy - 1);
  recomputeLeaseChargeMatchColumns(wsLease, lastSrcRow, lastVoyRow, unitKey);
  // Client Rent ↔ Voyager RENT, Client Subsidy ↔ Voyager SUBRNT (also tightens the YES/NO result).
  applyLeaseRentSubsidyComparison(wsLease);
  wsLease.applyBooleanConditionalFormat(7, 2, lastSrcRow, 5, MATCH_GREEN, MATCH_RED);
  for (let r = 7; r <= lastSrcRow; r++) {
    const f = wsLease.getCol(r, 'F');
    wsLease.setInterior(r, colLetterToIndex('F'), f === 'YES' ? MATCH_GREEN : MATCH_RED);
  }
  applyLeaseChargeSummary(wsLease, lastSrcRow);
}
