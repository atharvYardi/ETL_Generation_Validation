/**
 * Boston Post resident row alignment + validation (after Resident.bas import).
 * Pairs source (K:Q) with Voyager (S:Y) on the same row when unit+tenant match,
 * then lists source-only and Voyager-only tenants — matching rows sorted by unit first.
 */
import { cleanTrim, colLetterToIndex, normalizeComparableDate } from '../../utils/excel-common';
import { MATCH_GREEN, MATCH_RED } from '../../utils/macro-colors';
import {
  bostonPostTenantMatchKey,
  bostonPostTenantsMatch,
  compareBostonPostUnitsForSort,
  normalizeBostonPostUnitKey,
} from '../../utils/tenant-name.helpers';
import { CellValue, WorksheetAdapter } from '../../utils/worksheet-adapter';
import { WorkbookRuntime } from '../workbook-runtime';

const SHEET_RESIDENT = 'Resident';
const DATA_START = 7;

type ResidentRowSlice = {
  k: CellValue[];
  s: CellValue[];
};

function readSourceSlice(ws: WorksheetAdapter, row: number): CellValue[] {
  const out: CellValue[] = [];
  for (let c = colLetterToIndex('K'); c <= colLetterToIndex('Q'); c++) {
    out.push(ws.get(row, c));
  }
  return out;
}

function readVoyagerSlice(ws: WorksheetAdapter, row: number): CellValue[] {
  const out: CellValue[] = [];
  for (let c = colLetterToIndex('S'); c <= colLetterToIndex('Y'); c++) {
    out.push(ws.get(row, c));
  }
  return out;
}

function writeSourceSlice(ws: WorksheetAdapter, row: number, slice: CellValue[] | null): void {
  const cols = colLetterToIndex('Q') - colLetterToIndex('K') + 1;
  for (let i = 0; i < cols; i++) {
    ws.set(row, colLetterToIndex('K') + i, slice ? slice[i] : null);
  }
}

function writeVoyagerSlice(ws: WorksheetAdapter, row: number, slice: CellValue[] | null): void {
  const cols = colLetterToIndex('Y') - colLetterToIndex('S') + 1;
  for (let i = 0; i < cols; i++) {
    ws.set(row, colLetterToIndex('S') + i, slice ? slice[i] : null);
  }
}

function residentPairKey(unit: unknown, tenant: unknown): string {
  const u = normalizeBostonPostUnitKey(unit);
  const t = bostonPostTenantMatchKey(String(tenant ?? ''));
  if (u === '' || t === '') {
    return '';
  }
  return `${u}|${t}`;
}

function emptySourceSlice(): CellValue[] {
  return Array(colLetterToIndex('Q') - colLetterToIndex('K') + 1).fill(null);
}

function emptyVoyagerSlice(): CellValue[] {
  return Array(colLetterToIndex('Y') - colLetterToIndex('S') + 1).fill(null);
}

export function alignBostonPostResidentSourceVoyager(wsVal: WorksheetAdapter): void {
  const sourceRows: { key: string; k: CellValue[] }[] = [];
  const voyagerByKey = new Map<string, CellValue[]>();

  const lastK = wsVal.lastUsedRowInCol(colLetterToIndex('K'));
  for (let row = DATA_START; row <= lastK; row++) {
    const unit = wsVal.getCol(row, 'K');
    const tenant = wsVal.getCol(row, 'L');
    if (cleanTrim(unit ?? '') === '' || cleanTrim(tenant ?? '') === '') {
      continue;
    }
    const key = residentPairKey(unit, tenant);
    if (key !== '') {
      sourceRows.push({ key, k: readSourceSlice(wsVal, row) });
    }
  }

  const lastS = wsVal.lastUsedRowInCol(colLetterToIndex('S'));
  for (let row = DATA_START; row <= lastS; row++) {
    const unit = wsVal.getCol(row, 'S');
    const tenant = wsVal.getCol(row, 'T');
    if (cleanTrim(unit ?? '') === '' || cleanTrim(tenant ?? '') === '') {
      continue;
    }
    const key = residentPairKey(unit, tenant);
    if (key !== '' && !voyagerByKey.has(key)) {
      voyagerByKey.set(key, readVoyagerSlice(wsVal, row));
    }
  }

  const matched: ResidentRowSlice[] = [];
  const sourceOnly: ResidentRowSlice[] = [];
  const usedVoyagerKeys = new Set<string>();

  for (const src of sourceRows) {
    const voy = voyagerByKey.get(src.key);
    if (voy) {
      matched.push({ k: src.k, s: voy });
      usedVoyagerKeys.add(src.key);
    } else {
      sourceOnly.push({ k: src.k, s: emptyVoyagerSlice() });
    }
  }

  const voyagerOnly: ResidentRowSlice[] = [];
  for (const [key, s] of voyagerByKey) {
    if (!usedVoyagerKeys.has(key)) {
      voyagerOnly.push({ k: emptySourceSlice(), s });
    }
  }

  const byUnitThenTenant = (a: ResidentRowSlice, b: ResidentRowSlice): number => {
    const unitCmp = compareBostonPostUnitsForSort(a.k[0] ?? a.s[0], b.k[0] ?? b.s[0]);
    if (unitCmp !== 0) {
      return unitCmp;
    }
    const ta = bostonPostTenantMatchKey(String(a.k[1] ?? a.s[1] ?? ''));
    const tb = bostonPostTenantMatchKey(String(b.k[1] ?? b.s[1] ?? ''));
    return ta.localeCompare(tb);
  };

  matched.sort(byUnitThenTenant);
  sourceOnly.sort(byUnitThenTenant);
  voyagerOnly.sort(byUnitThenTenant);

  const ordered = [...matched, ...sourceOnly, ...voyagerOnly];
  const clearThrough = Math.max(
    wsVal.lastUsedRowInCol(colLetterToIndex('K')),
    wsVal.lastUsedRowInCol(colLetterToIndex('S')),
    DATA_START,
  );

  for (let row = DATA_START; row <= clearThrough + ordered.length; row++) {
    writeSourceSlice(wsVal, row, null);
    writeVoyagerSlice(wsVal, row, null);
    for (let c = 1; c <= 8; c++) {
      wsVal.set(row, c, null);
      wsVal.clearInteriorCell(row, c);
    }
  }

  let dest = DATA_START;
  for (const block of ordered) {
    writeSourceSlice(wsVal, dest, block.k.some((v) => cleanTrim(v ?? '') !== '') ? block.k : null);
    writeVoyagerSlice(wsVal, dest, block.s.some((v) => cleanTrim(v ?? '') !== '') ? block.s : null);
    dest += 1;
  }
}

function residentFieldValuesMatch(a: unknown, b: unknown): boolean {
  const da = normalizeComparableDate(a);
  const db = normalizeComparableDate(b);
  if (da && db) {
    return da === db;
  }
  return cleanTrim(String(a ?? '')) === cleanTrim(String(b ?? ''));
}

/** Same-row checks after alignment; tenant compare ignores middle initials on Voyager. */
export function applyBostonPostResidentValidationFormulas(
  runtime: WorkbookRuntime,
  wsVal: WorksheetAdapter,
): void {
  const lastRowK = wsVal.lastUsedRowInCol(colLetterToIndex('K'));
  const lastRowS = wsVal.lastUsedRowInCol(colLetterToIndex('S'));
  let lastValFormulaRow = Math.max(lastRowK, lastRowS);
  if (lastValFormulaRow < DATA_START) {
    lastValFormulaRow = DATA_START;
  }

  runtime.refreshFormulaEngine();

  for (let r = DATA_START; r <= lastValFormulaRow; r++) {
    const hasSource = cleanTrim(wsVal.getCol(r, 'K') ?? '') !== '';
    const hasVoyagerOnRow = cleanTrim(wsVal.getCol(r, 'S') ?? '') !== '';

    if (!hasSource) {
      continue;
    }

    const a = hasVoyagerOnRow;
    const b = a && bostonPostTenantsMatch(wsVal.getCol(r, 'L'), wsVal.getCol(r, 'T'));
    const c = a && residentFieldValuesMatch(wsVal.getCol(r, 'M'), wsVal.getCol(r, 'U'));
    const d = a && residentFieldValuesMatch(wsVal.getCol(r, 'N'), wsVal.getCol(r, 'V'));
    const e = a && residentFieldValuesMatch(wsVal.getCol(r, 'O'), wsVal.getCol(r, 'W'));
    const f = a && residentFieldValuesMatch(wsVal.getCol(r, 'P'), wsVal.getCol(r, 'X'));
    const g = a && residentFieldValuesMatch(wsVal.getCol(r, 'Q'), wsVal.getCol(r, 'Y'));
    const checks = [a, b, c, d, e, f, g];
    const h = checks.every((v) => v === true) ? 'Yes' : 'No';

    wsVal.setCol(r, 'A', a);
    wsVal.setCol(r, 'B', b);
    wsVal.setCol(r, 'C', c);
    wsVal.setCol(r, 'D', d);
    wsVal.setCol(r, 'E', e);
    wsVal.setCol(r, 'F', f);
    wsVal.setCol(r, 'G', g);
    wsVal.setCol(r, 'H', h);
  }

  wsVal.applyBooleanConditionalFormat(DATA_START, 1, lastValFormulaRow, 7, MATCH_GREEN, MATCH_RED);
  for (let r = DATA_START; r <= lastValFormulaRow; r++) {
    if (cleanTrim(wsVal.getCol(r, 'K') ?? '') === '') {
      continue;
    }
    const h = wsVal.getCol(r, 'H');
    if (h === 'Yes') {
      wsVal.setInterior(r, colLetterToIndex('H'), MATCH_GREEN);
    } else if (h === 'No') {
      wsVal.setInterior(r, colLetterToIndex('H'), MATCH_RED);
    }
  }

  const lastRowL = wsVal.lastUsedRowInCol(colLetterToIndex('L'));
  const lastRowT = wsVal.lastUsedRowInCol(colLetterToIndex('T'));
  wsVal.setCol(2, 'C', lastRowL >= DATA_START ? wsVal.countNonEmptyInColumn(colLetterToIndex('L'), DATA_START, lastRowL) : 0);
  wsVal.setCol(3, 'C', lastRowT >= DATA_START ? wsVal.countNonEmptyInColumn(colLetterToIndex('T'), DATA_START, lastRowT) : 0);
}
