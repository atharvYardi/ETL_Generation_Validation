/**
 * RealPage Resident / Roommate result layout: Source and Voyager records that belong together sit on
 * the same row (like the other platform's results grid), sorted by unit — matched units first, then
 * source-only, then Voyager-only.
 *
 * This is presentation only. The RealPage validation formulas are untouched and keep working on the
 * same data: they look Voyager rows up by unit (Resident) or by unit+name key (Roommate), and the first
 * Voyager row of each unit stays first, so every TRUE/FALSE result is the same as before the re-order.
 */
import { cleanTrim, colLetterToIndex } from '../../utils/excel-common';
import { normalizeUnitKey, tenantMatchKey } from '../../utils/tenant-name.helpers';
import type { CellValue, WorksheetAdapter } from '../../utils/worksheet-adapter';

const DATA_START = 7;

interface AlignedRow {
  src: CellValue[] | null;
  voy: CellValue[] | null;
}

function hasContent(slice: CellValue[]): boolean {
  return slice.some((v) => cleanTrim(v ?? '') !== '');
}

function readSlice(ws: WorksheetAdapter, row: number, cols: number[]): CellValue[] {
  return cols.map((c) => ws.get(row, c));
}

function readRows(ws: WorksheetAdapter, cols: number[], keyCol: number): CellValue[][] {
  const last = ws.lastUsedRowInCol(keyCol);
  const out: CellValue[][] = [];
  for (let r = DATA_START; r <= last; r++) {
    const slice = readSlice(ws, r, cols);
    if (hasContent(slice)) {
      out.push(slice);
    }
  }
  return out;
}

function unitOf(v: CellValue | undefined): string {
  return normalizeUnitKey(String(v ?? ''));
}

function compareUnits(a: string, b: string): number {
  return a.localeCompare(b, undefined, { numeric: true, sensitivity: 'base' });
}

/** Rows are written from `DATA_START`; everything the old layout used is cleared first. */
function writeAligned(
  ws: WorksheetAdapter,
  rows: AlignedRow[],
  srcCols: number[],
  voyCols: number[],
  clearCols: number[],
  oldLastRow: number,
): void {
  const clearThrough = Math.max(oldLastRow, DATA_START) + rows.length;
  for (let r = DATA_START; r <= clearThrough; r++) {
    for (const c of [...srcCols, ...voyCols]) {
      ws.set(r, c, null);
    }
    for (const c of clearCols) {
      ws.set(r, c, null);
      ws.clearInteriorCell(r, c);
    }
  }
  rows.forEach((row, i) => {
    const r = DATA_START + i;
    srcCols.forEach((c, idx) => ws.set(r, c, row.src ? row.src[idx] : null));
    voyCols.forEach((c, idx) => ws.set(r, c, row.voy ? row.voy[idx] : null));
  });
}

/**
 * Resident (RealPage). Validation pairs a source resident with the Voyager resident of the same unit,
 * so the rows are grouped by unit; inside a unit a source and Voyager resident with the same name are
 * placed together first, anything left over is paired in order so a name mismatch is visible side by side.
 */
export function alignRealPageResidentRows(ws: WorksheetAdapter): void {
  const srcCols = [11, 12, 13, 14, 15, 16, 17]; // K:Q
  const voyCols = [19, 20, 21, 22, 23, 24, 25]; // S:Y
  const srcRows = readRows(ws, srcCols, colLetterToIndex('K'));
  const voyRows = readRows(ws, voyCols, colLetterToIndex('S'));
  const oldLastRow = Math.max(ws.lastUsedRowInCol(colLetterToIndex('K')), ws.lastUsedRowInCol(colLetterToIndex('S')));

  const units = new Map<string, { src: CellValue[][]; voy: CellValue[][] }>();
  const groupOf = (unit: string) => {
    let g = units.get(unit);
    if (!g) {
      g = { src: [], voy: [] };
      units.set(unit, g);
    }
    return g;
  };
  srcRows.forEach((s) => groupOf(unitOf(s[0])).src.push(s));
  voyRows.forEach((v) => groupOf(unitOf(v[0])).voy.push(v));

  const matched: AlignedRow[] = [];
  const sourceOnly: AlignedRow[] = [];
  const voyagerOnly: AlignedRow[] = [];

  const unitKeys = [...units.keys()].sort(compareUnits);
  for (const unit of unitKeys) {
    const g = units.get(unit)!;
    if (unit === '' || g.voy.length === 0) {
      g.src.forEach((src) => sourceOnly.push({ src, voy: null }));
      g.voy.forEach((voy) => voyagerOnly.push({ src: null, voy }));
      continue;
    }
    if (g.src.length === 0) {
      g.voy.forEach((voy) => voyagerOnly.push({ src: null, voy }));
      continue;
    }

    const used = g.src.map(() => false);
    const partner = g.voy.map(() => -1);
    g.voy.forEach((v, i) => {
      const key = tenantMatchKey(String(v[1] ?? ''));
      if (key === '') {
        return;
      }
      const j = g.src.findIndex((s, idx) => !used[idx] && tenantMatchKey(String(s[1] ?? '')) === key);
      if (j >= 0) {
        partner[i] = j;
        used[j] = true;
      }
    });
    g.voy.forEach((_v, i) => {
      if (partner[i] >= 0) {
        return;
      }
      const j = used.indexOf(false);
      if (j >= 0) {
        partner[i] = j;
        used[j] = true;
      }
    });
    // Voyager keeps its original order inside the unit (the first Voyager row of a unit is the one the
    // validation looks up), so the results are exactly the ones the unsorted layout produced.
    g.voy.forEach((voy, i) => matched.push({ src: partner[i] >= 0 ? g.src[partner[i]] : null, voy }));
    g.src.forEach((src, j) => {
      if (!used[j]) {
        matched.push({ src, voy: null });
      }
    });
  }

  writeAligned(ws, [...matched, ...sourceOnly, ...voyagerOnly], srcCols, voyCols, [1, 2, 3, 4, 5, 6, 7, 8], oldLastRow);
}

/**
 * Roommate (RealPage). Validation matches on the unit+roommate key (column A against M), so records are
 * paired by that same key; unmatched source / Voyager roommates follow, each sorted by unit then name.
 * The key columns are rebuilt here from the unit and roommate name, exactly as the import builds them.
 */
export function alignRealPageRoommateRows(ws: WorksheetAdapter): void {
  const srcCols = [1, 8, 9, 10]; // A (key), H unit, I head, J roommate
  const voyCols = [13, 14, 15, 16]; // M (key), N unit, O resident, P roommate
  const srcRows = readRows(ws, [8, 9, 10], colLetterToIndex('H')).map((s) => [
    `${cleanTrim(s[0] ?? '')}${cleanTrim(s[2] ?? '')}`,
    ...s,
  ] as CellValue[]);
  const voyRows = readRows(ws, [14, 15, 16], colLetterToIndex('N')).map((v) => [
    `${cleanTrim(v[0] ?? '')}${cleanTrim(v[2] ?? '')}`,
    ...v,
  ] as CellValue[]);
  const oldLastRow = Math.max(ws.lastUsedRowInCol(colLetterToIndex('H')), ws.lastUsedRowInCol(colLetterToIndex('N')));

  const keyOf = (slice: CellValue[]): string => String(slice[0] ?? '').toLowerCase();
  const voyByKey = new Map<string, CellValue[]>();
  for (const v of voyRows) {
    const k = keyOf(v);
    if (k !== '' && !voyByKey.has(k)) {
      voyByKey.set(k, v);
    }
  }

  const bySortKey = (a: AlignedRow, b: AlignedRow): number => {
    const ua = unitOf(a.src ? a.src[1] : a.voy?.[1]);
    const ub = unitOf(b.src ? b.src[1] : b.voy?.[1]);
    const u = compareUnits(ua, ub);
    if (u !== 0) {
      return u;
    }
    const na = tenantMatchKey(String(a.src ? a.src[3] : (a.voy?.[3] ?? '')));
    const nb = tenantMatchKey(String(b.src ? b.src[3] : (b.voy?.[3] ?? '')));
    return na.localeCompare(nb);
  };

  const matched: AlignedRow[] = [];
  const sourceOnly: AlignedRow[] = [];
  const used = new Set<CellValue[]>();
  for (const src of srcRows) {
    const voy = voyByKey.get(keyOf(src));
    if (voy && !used.has(voy)) {
      used.add(voy);
      matched.push({ src, voy });
    } else {
      sourceOnly.push({ src, voy: null });
    }
  }
  const voyagerOnly: AlignedRow[] = voyRows.filter((v) => !used.has(v)).map((voy) => ({ src: null, voy }));

  matched.sort(bySortKey);
  sourceOnly.sort(bySortKey);
  voyagerOnly.sort(bySortKey);

  writeAligned(ws, [...matched, ...sourceOnly, ...voyagerOnly], srcCols, voyCols, [2, 3, 4], oldLastRow);
}
