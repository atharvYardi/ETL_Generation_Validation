import { cleanTrim, colLetterToIndex } from '../../utils/excel-common';
import { MATCH_GREEN, MATCH_RED } from '../../utils/macro-colors';
import {
  bostonPostTenantMatchKey,
  bostonPostTenantsMatch,
  compareBostonPostUnitsForSort,
  normalizeBostonPostUnitKey,
  normalizePersonNameForCompare,
} from '../../utils/tenant-name.helpers';
import { CellValue, WorksheetAdapter } from '../../utils/worksheet-adapter';
import { WorkbookRuntime } from '../workbook-runtime';

const SHEET_ROOMMATE = 'Roommate';
const DATA_START = 7;

export function roommateConcatMatchKey(unit: unknown, personName: unknown): string {
  const u = normalizeBostonPostUnitKey(unit);
  const n = normalizePersonNameForCompare(personName);
  return `${u}${n}`;
}

function readSourceSlice(ws: WorksheetAdapter, row: number): CellValue[] {
  const out: CellValue[] = [];
  for (let c = colLetterToIndex('H'); c <= colLetterToIndex('J'); c++) {
    out.push(ws.get(row, c));
  }
  return out;
}

function readVoyagerSlice(ws: WorksheetAdapter, row: number): CellValue[] {
  const out: CellValue[] = [];
  for (let c = colLetterToIndex('M'); c <= colLetterToIndex('P'); c++) {
    out.push(ws.get(row, c));
  }
  return out;
}

function writeSourceSlice(ws: WorksheetAdapter, row: number, slice: CellValue[] | null): void {
  for (let i = 0; i < 3; i++) {
    ws.set(row, colLetterToIndex('H') + i, slice ? slice[i] : null);
  }
}

function writeVoyagerSlice(ws: WorksheetAdapter, row: number, slice: CellValue[] | null): void {
  for (let i = 0; i < 4; i++) {
    ws.set(row, colLetterToIndex('M') + i, slice ? slice[i] : null);
  }
}

function roommatePairKey(unit: unknown, roommateName: unknown): string {
  const u = normalizeBostonPostUnitKey(unit);
  const n = bostonPostTenantMatchKey(String(roommateName ?? ''));
  if (u === '' || n === '') {
    return '';
  }
  return `${u}|${n}`;
}

export function alignBostonPostRoommateSourceVoyager(ws: WorksheetAdapter): void {
  const sourceRows: { key: string; h: CellValue[] }[] = [];
  const voyagerByKey = new Map<string, CellValue[]>();

  const lastH = ws.lastUsedRowInCol(colLetterToIndex('H'));
  for (let row = DATA_START; row <= lastH; row++) {
    const unit = ws.getCol(row, 'H');
    const rm = ws.getCol(row, 'J');
    if (cleanTrim(unit ?? '') === '' || cleanTrim(rm ?? '') === '') {
      continue;
    }
    const key = roommatePairKey(unit, rm);
    if (key !== '') {
      sourceRows.push({ key, h: readSourceSlice(ws, row) });
    }
  }

  const lastN = ws.lastUsedRowInCol(colLetterToIndex('N'));
  for (let row = DATA_START; row <= lastN; row++) {
    const unit = ws.getCol(row, 'N');
    const rm = ws.getCol(row, 'P');
    if (cleanTrim(unit ?? '') === '' || cleanTrim(rm ?? '') === '') {
      continue;
    }
    const key = roommatePairKey(unit, rm);
    if (key !== '' && !voyagerByKey.has(key)) {
      voyagerByKey.set(key, readVoyagerSlice(ws, row));
    }
  }

  const matched: { h: CellValue[]; v: CellValue[] }[] = [];
  const sourceOnly: { h: CellValue[]; v: CellValue[] }[] = [];
  const used = new Set<string>();

  for (const src of sourceRows) {
    const voy = voyagerByKey.get(src.key);
    if (voy) {
      matched.push({ h: src.h, v: voy });
      used.add(src.key);
    } else {
      sourceOnly.push({ h: src.h, v: [null, null, null, null] });
    }
  }

  const voyagerOnly: { h: CellValue[]; v: CellValue[] }[] = [];
  for (const [key, v] of voyagerByKey) {
    if (!used.has(key)) {
      voyagerOnly.push({ h: [null, null, null], v });
    }
  }

  const byUnitRm = (a: { h: CellValue[]; v: CellValue[] }, b: { h: CellValue[]; v: CellValue[] }): number => {
    const ua = a.h[0] ?? a.v[1];
    const ub = b.h[0] ?? b.v[1];
    const u = compareBostonPostUnitsForSort(ua, ub);
    if (u !== 0) {
      return u;
    }
    const ra = bostonPostTenantMatchKey(String(a.h[2] ?? a.v[3] ?? ''));
    const rb = bostonPostTenantMatchKey(String(b.h[2] ?? b.v[3] ?? ''));
    return ra.localeCompare(rb);
  };

  matched.sort(byUnitRm);
  sourceOnly.sort(byUnitRm);
  voyagerOnly.sort(byUnitRm);

  const ordered = [...matched, ...sourceOnly, ...voyagerOnly];
  const clearThrough = Math.max(lastH, lastN, DATA_START) + ordered.length;

  for (let row = DATA_START; row <= clearThrough; row++) {
    writeSourceSlice(ws, row, null);
    writeVoyagerSlice(ws, row, null);
    ws.setCol(row, 'A', null);
    for (let c = 2; c <= 4; c++) {
      ws.set(row, c, null);
      ws.clearInteriorCell(row, c);
    }
  }

  let dest = DATA_START;
  for (const block of ordered) {
    writeSourceSlice(ws, dest, block.h.some((v) => cleanTrim(v ?? '') !== '') ? block.h : null);
    writeVoyagerSlice(ws, dest, block.v.some((v) => cleanTrim(v ?? '') !== '') ? block.v : null);
    dest += 1;
  }
}

export function applyBostonPostRoommateValidation(
  runtime: WorkbookRuntime,
  wsRoommate: WorksheetAdapter,
  lastRowSource: number,
  lastRowVoy: number,
): void {
  let lastValRow = lastRowSource;
  if (lastValRow < DATA_START) {
    lastValRow = DATA_START;
  }

  runtime.refreshFormulaEngine();

  for (let r = DATA_START; r <= Math.max(lastValRow, lastRowVoy); r++) {
    const hUnit = wsRoommate.getCol(r, 'H');
    const hasSource = cleanTrim(hUnit ?? '') !== '';
    if (!hasSource) {
      continue;
    }

    const nUnit = wsRoommate.getCol(r, 'N');
    const hasVoy = cleanTrim(nUnit ?? '') !== '';

    const b =
      hasVoy &&
      normalizeBostonPostUnitKey(hUnit) === normalizeBostonPostUnitKey(nUnit);
    const c =
      b && bostonPostTenantsMatch(wsRoommate.getCol(r, 'I'), wsRoommate.getCol(r, 'O'));
    const d =
      b && bostonPostTenantsMatch(wsRoommate.getCol(r, 'J'), wsRoommate.getCol(r, 'P'));

    wsRoommate.setCol(r, 'B', b);
    wsRoommate.setCol(r, 'C', c);
    wsRoommate.setCol(r, 'D', d);
  }

  wsRoommate.applyBooleanConditionalFormat(DATA_START, 2, lastValRow, 4, MATCH_GREEN, MATCH_RED);

  wsRoommate.setCol(
    2,
    'B',
    lastRowSource >= DATA_START
      ? wsRoommate.countNonEmptyInColumn(colLetterToIndex('J'), DATA_START, lastRowSource)
      : 0,
  );
  wsRoommate.setCol(
    3,
    'B',
    lastRowVoy >= DATA_START
      ? wsRoommate.countNonEmptyInColumn(colLetterToIndex('P'), DATA_START, lastRowVoy)
      : 0,
  );
}

export function refreshRoommateMatchKeys(wsRoommate: WorksheetAdapter, lastRowSource: number, lastRowVoy: number): void {
  for (let rowA = DATA_START; rowA <= lastRowSource; rowA++) {
    wsRoommate.setCol(
      rowA,
      'A',
      roommateConcatMatchKey(wsRoommate.getCol(rowA, 'H'), wsRoommate.getCol(rowA, 'J')),
    );
  }
  for (let row = DATA_START; row <= lastRowVoy; row++) {
    const unit = wsRoommate.getCol(row, 'N');
    const rm = wsRoommate.getCol(row, 'P');
    if (cleanTrim(unit ?? '') === '' && cleanTrim(rm ?? '') === '') {
      continue;
    }
    wsRoommate.setCol(row, 'M', roommateConcatMatchKey(unit, rm));
  }
}
