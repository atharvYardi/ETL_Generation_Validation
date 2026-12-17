import { cleanTrim, colLetterToIndex, vbaVal } from './excel-common';
import type { ClientValidationReportRow, ClientValidationStatus } from '../models/client-validation-report.models';
import type { WorksheetAdapter } from './worksheet-adapter';
import { personNamesMatch } from './person-name.helpers';
import { normalizeBostonPostUnitKey } from './tenant-name.helpers';
import { compareChargePrepay } from './charge-prepay.compare';
import { CP_COL_VOY_CURRENT, parseAmountPreserveSign } from './charge-prepay.helpers';
import {
  extractLeaseChargesClientReportRows,
  leaseResidentNamesMatch,
} from './client-validation-report.lease-charges.data';

export { extractLeaseChargesClientReportRows };

function fmtBoolCell(raw: unknown): boolean {
  if (raw === true) {
    return true;
  }
  const t = cleanTrim(String(raw ?? '')).toUpperCase();
  return t === 'TRUE' || t === 'YES';
}

function fmtAmount(raw: unknown): string {
  if (raw === null || raw === undefined || raw === '') {
    return '';
  }
  const n = vbaVal(raw);
  if (Number.isFinite(n)) {
    return String(n);
  }
  return cleanTrim(String(raw));
}

/** Read Security Deposit validation sheet rows (reuses populated Hâ€“P / Aâ€“F; no new validation). */
export function extractSecurityDepositClientReportRows(
  ws: WorksheetAdapter,
): ClientValidationReportRow[] {
  const colA = 1;
  const colB = colLetterToIndex('B');
  const colC = colLetterToIndex('C');
  const colD = colLetterToIndex('D');
  const colE = colLetterToIndex('E');
  const colF = colLetterToIndex('F');
  const colH = colLetterToIndex('H');
  const colI = colLetterToIndex('I');
  const colJ = colLetterToIndex('J');
  const colK = colLetterToIndex('K');
  const colM = colLetterToIndex('M');
  const colN = colLetterToIndex('N');
  const colO = colLetterToIndex('O');
  const colP = colLetterToIndex('P');

  const byResCode = new Map<
    string,
    { voyUnit: string; voyName: string; voyBalance: string; sheetRow: number }
  >();
  const lastVoy = Math.max(ws.lastUsedRowInCol(colN), ws.lastUsedRowInCol(colM), 6);
  for (let r = 7; r <= lastVoy; r++) {
    const code = cleanTrim(ws.get(r, colN));
    if (code === '' || byResCode.has(code)) {
      continue;
    }
    byResCode.set(code, {
      voyUnit: cleanTrim(ws.getText(r, colM)),
      voyName: cleanTrim(ws.get(r, colO)),
      voyBalance: fmtAmount(ws.get(r, colP)),
      sheetRow: r,
    });
  }

  const rows: ClientValidationReportRow[] = [];
  const lastSrc = Math.max(ws.lastUsedRowInCol(colH), ws.lastUsedRowInCol(colI), 6);
  for (let r = 7; r <= lastSrc; r++) {
    const sourceUnit = cleanTrim(ws.getText(r, colH));
    const personName = cleanTrim(ws.get(r, colI));
    if (sourceUnit === '' && personName === '') {
      continue;
    }

    const tCode = cleanTrim(ws.get(r, colK));
    const voy = tCode ? byResCode.get(tCode) : undefined;

    const unitOk = fmtBoolCell(ws.get(r, colC));
    const nameOk = fmtBoolCell(ws.get(r, colD));
    const depositOk = fmtBoolCell(ws.get(r, colE));
    let validationStatus: ClientValidationReportRow['validationStatus'] = 'Fail';
    if (unitOk && nameOk && depositOk) {
      validationStatus = 'Pass';
    } else if (unitOk || nameOk || depositOk) {
      validationStatus = 'Partial';
    }

    const srcBal = fmtAmount(ws.get(r, colJ));
    const voyBal = voy?.voyBalance ?? '';
    let comments = cleanTrim(ws.get(r, colF));
    if (srcBal !== '' && voyBal !== '' && srcBal !== voyBal) {
      const diff = vbaVal(ws.get(r, colJ)) - vbaVal(voyBal);
      const diffNote = `Difference: ${diff}`;
      comments = comments ? `${comments}; ${diffNote}` : diffNote;
    }

    rows.push({
      sourceSheetRow: r,
      voyagerSheetRow: voy?.sheetRow ?? 0,
      sourceUnit,
      voyagerUnit: voy?.voyUnit ?? cleanTrim(ws.getText(r, colM)),
      personName,
      voyagerPersonName: cleanTrim(ws.get(r, colB)) || (voy?.voyName ?? ''),
      voyagerTenantCode: tCode,
      balanceOnHand: srcBal,
      voyagerBalanceOnHand: voyBal,
      validationStatus,
      comments,
    });
  }

  return rows;
}

/** Charge & Prepay: one row per source line on validation sheet. */
/** "(34.00)" style amount for the report (negatives in brackets); blank when there is no number. */
export function fmtReportAmount(raw: unknown): string {
  const n = parseAmountPreserveSign(raw);
  if (n === null) {
    return '';
  }
  const text = Math.abs(n).toFixed(2).replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  return n < 0 ? `(${text})` : text;
}

function boolText(raw: unknown): string {
  const t = cleanTrim(String(raw ?? '')).toUpperCase();
  if (raw === true || t === 'TRUE' || t === 'YES') {
    return 'TRUE';
  }
  if (raw === false || t === 'FALSE' || t === 'NO') {
    return 'FALSE';
  }
  return '';
}

export function extractChargePrepayClientReportRows(
  ws: WorksheetAdapter,
  wsCfg?: WorksheetAdapter | null,
): ClientValidationReportRow[] {
  const colH = 8;
  const colI = 9;
  const colJ = 10;
  const colK = 11;
  const colM = 13;
  const colN = 14;
  const colP = 16;
  const colQ = 17;
  const colF = colLetterToIndex('F');

  // Voyager Tenant Name / Charge Code / Current Amount come from the Voyager record each line was
  // compared with (data already in memory on this sheet — no per-row lookups). When no Voyager
  // tenant matched, the closest record (same tenant, other unit) or the tenant(s) living in the
  // unit are shown; missing values stay blank.
  const compared = wsCfg ? compareChargePrepay(ws, wsCfg) : null;
  const bySourceRow = new Map((compared?.source ?? []).map((s) => [s.row, s]));

  const rows: ClientValidationReportRow[] = [];
  const last = Math.max(ws.lastUsedRowInCol(colH), 6);
  for (let r = 7; r <= last; r++) {
    const sourceUnit = cleanTrim(ws.getText(r, colH));
    const personName = cleanTrim(ws.get(r, colI));
    if (sourceUnit === '' && personName === '') {
      continue;
    }
    const tenantOk = fmtBoolCell(ws.get(r, 3));
    const chargeOk = fmtBoolCell(ws.get(r, 4));
    const amountOk = fmtBoolCell(ws.get(r, 5));
    let validationStatus: ClientValidationStatus = 'Fail';
    if (tenantOk && chargeOk && amountOk) {
      validationStatus = 'Pass';
    } else if (tenantOk || chargeOk || amountOk) {
      validationStatus = 'Partial';
    }

    // Without a comparison (no Config sheet) the same sheet row is used, as before.
    const hit = bySourceRow.get(r);
    const voyRow = hit ? hit.voyagerRow : compared ? 0 : r;
    const voyName = voyRow > 0 ? cleanTrim(ws.get(voyRow, colN)) : '';

    rows.push({
      sourceSheetRow: r,
      voyagerSheetRow: voyRow,
      sourceUnit,
      voyagerUnit: voyRow > 0 ? cleanTrim(ws.getText(voyRow, colM)) : '',
      personName,
      voyagerPersonName: voyName || (hit?.voyagerNameHint ?? ''),
      voyagerTenantCode: '',
      chargeLabel: cleanTrim(ws.get(r, colJ)),
      voyagerChargeLabel: voyRow > 0 ? cleanTrim(ws.get(voyRow, colP)) : '',
      amount: fmtReportAmount(ws.get(r, colK)),
      voyagerAmount: voyRow > 0 ? fmtReportAmount(ws.get(voyRow, colQ)) : '',
      voyagerCurrentAmount: voyRow > 0 ? fmtReportAmount(ws.get(voyRow, CP_COL_VOY_CURRENT)) : '',
      tenantValidation: boolText(ws.get(r, 3)),
      chargeValidation: boolText(ws.get(r, 4)),
      amountValidation: boolText(ws.get(r, 5)),
      validationStatus,
      comments: cleanTrim(ws.get(r, colF)),
    });
  }
  return rows;
}

export function extractClientReportRows(
  moduleId: string,
  ws: WorksheetAdapter | null,
  wsCfg?: WorksheetAdapter | null,
): ClientValidationReportRow[] {
  if (!ws) {
    return [];
  }
  switch (moduleId) {
    case 'security-deposit':
      return extractSecurityDepositClientReportRows(ws);
    case 'lease-charges':
      return extractLeaseChargesClientReportRows(ws);
    case 'charge-prepay':
      return extractChargePrepayClientReportRows(ws, wsCfg);
    default:
      return [];
  }
}

/** Match a client source row to validation sheet row (Security Deposit). */
export function matchSecDepClientRowToValidation(
  clientUnit: string,
  clientPersonName: string,
  validationRows: ClientValidationReportRow[],
): ClientValidationReportRow | undefined {
  const u = normalizeBostonPostUnitKey(clientUnit);
  for (const row of validationRows) {
    if (normalizeBostonPostUnitKey(row.sourceUnit) !== u) {
      continue;
    }
    if (
      personNamesMatch(clientPersonName, row.personName) ||
      personNamesMatch(clientPersonName, row.voyagerPersonName)
    ) {
      return row;
    }
  }
  return undefined;
}

export function matchLeaseClientRowToValidation(
  clientUnit: string,
  clientPersonName: string,
  validationRows: ClientValidationReportRow[],
): ClientValidationReportRow | undefined {
  const u = normalizeBostonPostUnitKey(clientUnit);
  for (const row of validationRows) {
    if (normalizeBostonPostUnitKey(row.sourceUnit) !== u) {
      continue;
    }
    if (
      leaseResidentNamesMatch(clientPersonName, row.personName) ||
      leaseResidentNamesMatch(clientPersonName, row.voyagerPersonName)
    ) {
      return row;
    }
  }
  return undefined;
}
