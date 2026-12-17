import { cleanTrim } from '../../utils/excel-common';
import { personNamesMatch } from '../../utils/person-name.helpers';
import { WorksheetAdapter } from '../../utils/worksheet-adapter';

export function findRowByText(ws: WorksheetAdapter, searchText: string): number {
  const lastRow = ws.lastUsedRowInCol(1);
  for (let r = 1; r <= lastRow; r++) {
    const lastCol = ws.lastColInRow(r);
    for (let c = 1; c <= lastCol; c++) {
      const cellText = cleanTrim(String(ws.get(r, c) ?? '').replace(/\r|\n/g, ''));
      if (cellText.localeCompare(searchText, undefined, { sensitivity: 'accent' }) === 0) {
        return r;
      }
    }
  }
  return 0;
}

export function rowIsBlankKZeroAmt(ws: WorksheetAdapter, r: number): boolean {
  if (cleanTrim(ws.getCol(r, 'K') ?? '') !== '') {
    return false;
  }
  const lv = ws.getCol(r, 'L');
  if (lv === null || lv === undefined || lv === '') {
    return true;
  }
  if (typeof lv === 'number' && lv === 0) {
    return true;
  }
  const n = Number(lv);
  return !Number.isNaN(n) && n === 0;
}

/** Parse rent-roll currency strings (e.g. "1,166.00 ", "0.00 ") for macro parity with VBA `amt <> 0`. */
function labelsEqual(a: string, b: string): boolean {
  return cleanTrim(a).localeCompare(cleanTrim(b), undefined, { sensitivity: 'accent' }) === 0;
}

/**
 * Voyager charge code a source Config line is validated against.
 * The tool Config lists the client's own wording ("rent", "subsidy"); Voyager books the subsidy
 * as charge code SUBRNT, so a "subsidy" line maps to SUBRNT. Every other code is used as configured.
 */
export function voyagerChargeCodeForConfig(columnName: string, chargeCode: string): string {
  const code = cleanTrim(chargeCode);
  const lower = code.toLowerCase();
  if (lower === 'subsidy' || lower === 'subsidies' || (lower === '' && /subsid/i.test(columnName))) {
    return 'SUBRNT';
  }
  return code;
}

export function chargeCodesEqual(a: string, b: string): boolean {
  return labelsEqual(a, b);
}

function amountsEqual(a: unknown, b: unknown): boolean {
  const na = parseLeaseChargeAmount(a);
  const nb = parseLeaseChargeAmount(b);
  if (na !== null && nb !== null) {
    return na === nb;
  }
  return labelsEqual(String(a ?? ''), String(b ?? ''));
}

export function parseLeaseChargeAmount(amt: unknown): number | null {
  if (amt === null || amt === undefined) {
    return null;
  }
  if (typeof amt === 'number') {
    return Number.isNaN(amt) ? null : amt;
  }
  const s = cleanTrim(String(amt)).replace(/,/g, '');
  if (s === '') {
    return null;
  }
  const n = Number(s);
  return Number.isNaN(n) ? null : n;
}

/** Mirrors LeaseCharges.bas: skip blank and zero amounts (including "0.00" strings). */
export function leaseChargeAmountIncluded(amt: unknown): boolean {
  if (amt === null || amt === undefined) {
    return false;
  }
  if (typeof amt === 'string' && cleanTrim(amt) === '') {
    return false;
  }
  const n = parseLeaseChargeAmount(amt);
  if (n === null) {
    return true;
  }
  return n !== 0;
}

export function voyagerResidentNameIsVacant(nameVal: string): boolean {
  const t = cleanTrim(nameVal);
  if (t === '') {
    return false;
  }
  if (t.localeCompare('VACANT', undefined, { sensitivity: 'accent' }) === 0) {
    return true;
  }
  return t.toLowerCase().includes('vacant');
}

export function dedupeBlankPlaceholderSourceRows(ws: WorksheetAdapter, destRow: number): number {
  let lastRow = destRow - 1;
  if (lastRow < 7) {
    return destRow;
  }

  const dictHasRealCharge = new Set<string>();
  const dictUnitHasOccupant = new Set<string>();

  for (let r = 7; r <= lastRow; r++) {
    const unitKey = cleanTrim(ws.getCol(r, 'I') ?? '');
    const jVal = cleanTrim(ws.getCol(r, 'J') ?? '');
    const k = `${unitKey}|${jVal}`;
    if (cleanTrim(ws.getCol(r, 'K') ?? '') !== '') {
      dictHasRealCharge.add(k);
    }
    if (jVal !== '' && jVal.toUpperCase() !== 'VACANT') {
      dictUnitHasOccupant.add(unitKey);
    }
  }

  const dictSeenPlaceholder = new Set<string>();
  const rowsToDelete: number[] = [];

  for (let r = 7; r <= lastRow; r++) {
    const unitKey = cleanTrim(ws.getCol(r, 'I') ?? '');
    const jVal = cleanTrim(ws.getCol(r, 'J') ?? '');

    if (jVal.toUpperCase() === 'VACANT' && dictUnitHasOccupant.has(unitKey)) {
      rowsToDelete.push(r);
      continue;
    }
    if (!rowIsBlankKZeroAmt(ws, r)) {
      continue;
    }
    const k = `${unitKey}|${jVal}`;
    if (dictHasRealCharge.has(k) || dictSeenPlaceholder.has(k)) {
      rowsToDelete.push(r);
    } else {
      dictSeenPlaceholder.add(k);
    }
  }

  for (let i = rowsToDelete.length - 1; i >= 0; i--) {
    ws.deleteRow(rowsToDelete[i]);
    destRow -= 1;
  }
  return destRow;
}

export function dedupeVoyagerVacantVsOccupant(ws: WorksheetAdapter, destRowVoy: number): number {
  const lastRow = destRowVoy - 1;
  if (lastRow < 7) {
    return destRowVoy;
  }

  const dictUnitHasOccupant = new Set<string>();
  for (let r = 7; r <= lastRow; r++) {
    const unitKey = cleanTrim(ws.getCol(r, 'N') ?? '');
    const oVal = cleanTrim(ws.getCol(r, 'O') ?? '');
    if (unitKey !== '' && oVal !== '' && !voyagerResidentNameIsVacant(oVal)) {
      dictUnitHasOccupant.add(unitKey);
    }
  }

  const kept: [unknown, unknown, unknown, unknown][] = [];
  for (let r = 7; r <= lastRow; r++) {
    const unitKey = cleanTrim(ws.getCol(r, 'N') ?? '');
    const oVal = cleanTrim(ws.getCol(r, 'O') ?? '');
    const pVal = cleanTrim(ws.getCol(r, 'P') ?? '');
    const qv = ws.getCol(r, 'Q');
    if (unitKey === '' && oVal === '' && pVal === '' && (qv === null || qv === '')) {
      continue;
    }
    if (unitKey !== '' && voyagerResidentNameIsVacant(oVal) && dictUnitHasOccupant.has(unitKey)) {
      continue;
    }
    kept.push([ws.getCol(r, 'N'), ws.getCol(r, 'O'), ws.getCol(r, 'P'), ws.getCol(r, 'Q')]);
  }

  for (let r = 7; r <= lastRow; r++) {
    for (const col of ['N', 'O', 'P', 'Q']) {
      ws.setCol(r, col, null);
    }
  }
  let newR = 7;
  for (const oneRow of kept) {
    ws.setCol(newR, 'N', oneRow[0] as string);
    ws.setCol(newR, 'O', oneRow[1] as string);
    ws.setCol(newR, 'P', oneRow[2] as string);
    ws.setCol(newR, 'Q', oneRow[3] as import('../../utils/worksheet-adapter').CellValue);
    newR += 1;
  }
  return newR;
}

/** Mirrors Excel UNIQUE(FILTER(VSTACK(P7:Pn,Z7:Zn),…<>"")) spill order. */
export function uniqueLeaseChargeCodesVbaOrder(ws: WorksheetAdapter, summaryLast: number): string[] {
  const ordered: string[] = [];
  const seen = new Set<string>();
  const pushUnique = (raw: unknown) => {
    const t = cleanTrim(String(raw ?? ''));
    if (t === '') {
      return;
    }
    const key = t.toLocaleLowerCase();
    if (seen.has(key)) {
      return;
    }
    seen.add(key);
    ordered.push(t);
  };
  for (let r = 7; r <= summaryLast; r++) {
    pushUnique(ws.getCol(r, 'P'));
  }
  for (let r = 7; r <= summaryLast; r++) {
    pushUnique(ws.getCol(r, 'Z'));
  }
  return ordered;
}

function sumIfsNumeric(
  ws: WorksheetAdapter,
  fromRow: number,
  toRow: number,
  sumCol: string,
  matchCol: string,
  matchValue: string,
): number {
  let total = 0;
  for (let r = fromRow; r <= toRow; r++) {
    if (!chargeCodesEqual(cleanTrim(ws.getCol(r, matchCol) ?? ''), matchValue)) {
      continue;
    }
    const parsed = parseLeaseChargeAmount(ws.getCol(r, sumCol));
    const n = parsed ?? Number(ws.getCol(r, sumCol));
    if (!Number.isNaN(n)) {
      total += n;
    }
  }
  return total;
}

/** SUM(FILTER(L, (Z=_c)*(ISERROR(SEARCH("50059",G))))) — 50059 remark excluded from U. */
function sumSourceExcluding50059Remark(
  ws: WorksheetAdapter,
  fromRow: number,
  toRow: number,
  charge: string,
): number {
  let total = 0;
  for (let r = fromRow; r <= toRow; r++) {
    if (!chargeCodesEqual(cleanTrim(ws.getCol(r, 'Z') ?? ''), charge)) {
      continue;
    }
    const g = String(ws.getCol(r, 'G') ?? '');
    if (g.toLowerCase().includes('50059')) {
      continue;
    }
    const n = Number(ws.getCol(r, 'L'));
    if (!Number.isNaN(n)) {
      total += n;
    }
  }
  return total;
}

export function applyLeaseChargeSummary(ws: WorksheetAdapter, _lastSrcRow?: number): void {
  const summaryLast = 9924;
  for (let r = 6; r <= ws.rowsCount; r++) {
    for (const col of ['S', 'T', 'U', 'V', 'W']) {
      ws.setCol(r, col, null);
    }
  }

  const charges = uniqueLeaseChargeCodesVbaOrder(ws, summaryLast);
  let row = 6;
  for (const charge of charges) {
    ws.setCol(row, 'S', charge);
    const sumL = sumIfsNumeric(ws, 7, summaryLast, 'L', 'Z', charge);
    const sumLExcl50059 = sumSourceExcluding50059Remark(ws, 7, summaryLast, charge);
    const sumQ = sumIfsNumeric(ws, 7, summaryLast, 'Q', 'P', charge);
    ws.setCol(row, 'T', sumL);
    ws.setCol(row, 'U', sumLExcl50059);
    ws.setCol(row, 'V', sumQ);
    ws.setCol(row, 'W', sumLExcl50059 - sumQ);
    row += 1;
  }
  if (charges.length === 0) {
    return;
  }
  const totRow = row;
  ws.setCol(totRow, 'S', 'Total');
  let tT = 0;
  let tU = 0;
  let tV = 0;
  let tW = 0;
  for (let r = 6; r < totRow; r++) {
    tT += Number(ws.getCol(r, 'T') ?? 0);
    tU += Number(ws.getCol(r, 'U') ?? 0);
    tV += Number(ws.getCol(r, 'V') ?? 0);
    tW += Number(ws.getCol(r, 'W') ?? 0);
  }
  ws.setCol(totRow, 'T', tT);
  ws.setCol(totRow, 'U', tU);
  ws.setCol(totRow, 'V', tV);
  ws.setCol(totRow, 'W', tW);
}

export type LeaseChargeUnitKeyFn = (unit: unknown) => string;

type VoyagerRow = { n: string; o: string; p: string; q: import('../../utils/worksheet-adapter').CellValue };

/**
 * Places Voyager N:Q on the same row as the matching source line (unit + charge / vacant rule),
 * then appends unmatched Voyager rows in source unit order.
 */
export function alignVoyagerRowsToSourceOrder(
  ws: WorksheetAdapter,
  lastSrcRow: number,
  destRowVoy: number,
  unitKey: LeaseChargeUnitKeyFn,
): number {
  if (lastSrcRow < 7 || destRowVoy <= 7) {
    return destRowVoy;
  }

  const voyRows: VoyagerRow[] = [];
  for (let r = 7; r < destRowVoy; r++) {
    voyRows.push({
      n: cleanTrim(String(ws.getCol(r, 'N') ?? '')),
      o: cleanTrim(String(ws.getCol(r, 'O') ?? '')),
      p: cleanTrim(String(ws.getCol(r, 'P') ?? '')),
      q: ws.getCol(r, 'Q'),
    });
  }

  const clearThrough = Math.max(lastSrcRow, destRowVoy - 1) + voyRows.length;
  for (let r = 7; r <= clearThrough; r++) {
    for (const col of ['N', 'O', 'P', 'Q']) {
      ws.setCol(r, col, null);
    }
  }

  const unitOrder: string[] = [];
  const seenUnits = new Set<string>();
  for (let r = 7; r <= lastSrcRow; r++) {
    const u = unitKey(ws.getCol(r, 'A'));
    if (u !== '' && !seenUnits.has(u)) {
      seenUnits.add(u);
      unitOrder.push(u);
    }
  }

  const writeVoy = (row: number, v: VoyagerRow) => {
    ws.setCol(row, 'N', v.n);
    ws.setCol(row, 'O', v.o);
    ws.setCol(row, 'P', v.p);
    ws.setCol(row, 'Q', v.q);
  };

  let nextSpill = lastSrcRow + 1;
  for (let r = 7; r <= lastSrcRow; r++) {
    const unit = unitKey(ws.getCol(r, 'A'));
    const name = cleanTrim(ws.getCol(r, 'J') ?? '');
    const z = cleanTrim(ws.getCol(r, 'Z') ?? '');
    const srcK = cleanTrim(ws.getCol(r, 'K') ?? '');
    const srcL = parseLeaseChargeAmount(ws.getCol(r, 'L')) ?? 0;
    const vacantOrBlank =
      name.localeCompare('VACANT', undefined, { sensitivity: 'accent' }) === 0 ||
      (srcK === '' && srcL === 0);

    let pickIdx = -1;
    let pickNameMatch = false;
    for (let i = 0; i < voyRows.length; i++) {
      const v = voyRows[i];
      if (unitKey(v.n) !== unit) {
        continue;
      }
      if (vacantOrBlank) {
        if (personNamesMatch(v.o, name) && v.p === '') {
          pickIdx = i;
          break;
        }
        continue;
      }
      if (!chargeCodesEqual(v.p, z)) {
        continue;
      }
      const nameMatch = personNamesMatch(v.o, name);
      if (pickIdx < 0 || (nameMatch && !pickNameMatch)) {
        pickIdx = i;
        pickNameMatch = nameMatch;
        if (nameMatch) {
          break;
        }
      }
    }

    if (pickIdx >= 0) {
      writeVoy(r, voyRows.splice(pickIdx, 1)[0]);
    }
  }

  voyRows.sort((a, b) => {
    const ia = unitOrder.indexOf(unitKey(a.n));
    const ib = unitOrder.indexOf(unitKey(b.n));
    const ai = ia === -1 ? unitOrder.length + 1 : ia;
    const bi = ib === -1 ? unitOrder.length + 1 : ib;
    if (ai !== bi) {
      return ai - bi;
    }
    const nameCmp = a.o.localeCompare(b.o, undefined, { sensitivity: 'accent' });
    if (nameCmp !== 0) {
      return nameCmp;
    }
    return a.p.localeCompare(b.p, undefined, { sensitivity: 'accent' });
  });

  for (const v of voyRows) {
    writeVoy(nextSpill, v);
    nextSpill += 1;
  }

  return nextSpill;
}

/** Excel COUNTIFS/SUMIFS text compares are case-insensitive; HyperFormula is not — mirror Excel in TS. */
export function recomputeLeaseChargeMatchColumns(
  ws: WorksheetAdapter,
  lastSrcRow: number,
  lastVoyRow: number,
  unitKey: LeaseChargeUnitKeyFn = (u) => cleanTrim(String(u ?? '')),
): void {
  for (let r = 7; r <= lastSrcRow; r++) {
    const unit = unitKey(ws.getCol(r, 'A'));
    const name = cleanTrim(ws.getCol(r, 'J') ?? '');
    const srcK = cleanTrim(ws.getCol(r, 'K') ?? '');
    const srcL = parseLeaseChargeAmount(ws.getCol(r, 'L')) ?? 0;
    const mappedZ = cleanTrim(ws.getCol(r, 'Z') ?? '');
    const vacantOrBlank =
      name.localeCompare('VACANT', undefined, { sensitivity: 'accent' }) === 0 ||
      (srcK === '' && srcL === 0);

    let b = false;
    let c = false;
    let d = false;
    let e = false;

    for (let vr = 7; vr <= lastVoyRow; vr++) {
      const vUnit = unitKey(ws.getCol(vr, 'N'));
      const vName = cleanTrim(ws.getCol(vr, 'O') ?? '');
      const vCharge = cleanTrim(ws.getCol(vr, 'P') ?? '');
      const vAmt = ws.getCol(vr, 'Q');

      if (vUnit === '' && vName === '' && vCharge === '' && (vAmt === null || vAmt === '')) {
        continue;
      }
      if (!labelsEqual(vUnit, unit)) {
        continue;
      }
      b = true;
      if (personNamesMatch(vName, name)) {
        c = true;
      }
      if (vacantOrBlank) {
        if (!personNamesMatch(vName, name)) {
          continue;
        }
        if (vCharge === '') {
          d = true;
          if (amountsEqual(vAmt, srcL)) {
            e = true;
          }
          if (srcL === 0 && (vAmt === null || cleanTrim(String(vAmt ?? '')) === '')) {
            e = true;
          }
        }
      } else {
        if (chargeCodesEqual(vCharge, mappedZ)) {
          d = true;
          if (amountsEqual(vAmt, srcL)) {
            e = true;
          }
        }
      }
    }

    ws.setCol(r, 'B', b);
    ws.setCol(r, 'C', c);
    ws.setCol(r, 'D', d);
    ws.setCol(r, 'E', e);
    ws.setCol(r, 'F', b && c && d && e ? 'YES' : 'NO');
  }
}
