import { cleanTrim, parseA1, strCompare, worksheetTrim } from './excel-common';
import { WorksheetAdapter } from './worksheet-adapter';

function resCleanHeaderText(v: unknown): string {
  return worksheetTrim(String(v ?? '').replace(/\u00a0/g, ' '));
}

function resGridScanLastRow(ws: WorksheetAdapter): number {
  const bounds = ws.usedRangeBounds();
  if (!bounds) {
    return 75;
  }
  const last = bounds.r2;
  return Math.min(500, Math.max(75, last));
}

function resGridScanLastCol(ws: WorksheetAdapter): number {
  const bounds = ws.usedRangeBounds();
  if (!bounds) {
    return 120;
  }
  const last = bounds.c2;
  return Math.min(450, Math.max(60, last));
}

export function resFindHeaderCell(
  ws: WorksheetAdapter,
  headerText: string,
): { row: number; col: number } {
  const target = resCleanHeaderText(headerText);
  if (target === '') {
    return { row: 0, col: 0 };
  }
  const lastR = resGridScanLastRow(ws);
  const lastC = resGridScanLastCol(ws);
  for (let r = 1; r <= lastR; r++) {
    for (let c = 1; c <= lastC; c++) {
      const cellVal = resCleanHeaderText(ws.get(r, c));
      if (strCompare(cellVal, target)) {
        return { row: r, col: c };
      }
    }
  }
  return { row: 0, col: 0 };
}

export function resFindHeaderColumn(ws: WorksheetAdapter, headerText: string): number {
  return resFindHeaderCell(ws, headerText).col;
}

export function resFindHeaderRow(ws: WorksheetAdapter, headerText: string): number {
  return resFindHeaderCell(ws, headerText).row;
}

export function configSheetHeader(ws: WorksheetAdapter, cellB: string, cellC: string): string {
  const bRef = parseA1(cellB);
  const cRef = parseA1(cellC);
  const v1 = cleanTrim(ws.get(bRef.row, bRef.col) ?? '');
  if (v1 !== '') {
    return v1;
  }
  return cleanTrim(ws.get(cRef.row, cRef.col) ?? '');
}

function configRowLooksLikeFieldLabel(s: string): boolean {
  const t = s.toLowerCase();
  if (s.trimEnd().endsWith(':')) {
    return true;
  }
  if (t.includes('header column')) {
    return true;
  }
  return t.includes('mapping') && s.length > 12;
}

function configContactSourceHeaderRow(ws: WorksheetAdapter, r: number): string {
  const b = cleanTrim(ws.get(r, 2) ?? '');
  const c = cleanTrim(ws.get(r, 3) ?? '');
  if (b === '' && c === '') {
    return '';
  }
  if (b !== '' && configRowLooksLikeFieldLabel(b)) {
    return c !== '' ? c : '';
  }
  return b !== '' ? b : c;
}

export function configContactResolveRow(ws: WorksheetAdapter, preferredRow: number): string {
  for (let r = preferredRow; r <= preferredRow + 1; r++) {
    const s = configContactSourceHeaderRow(ws, r);
    if (s !== '') {
      return s;
    }
  }
  return '';
}

export function resolveContactLevelSheet(
  worksheets: WorksheetAdapter[],
  unitHdr: string,
  firstHdr: string,
  lastHdr: string,
): WorksheetAdapter | undefined {
  if (cleanTrim(unitHdr) === '' || cleanTrim(firstHdr) === '' || cleanTrim(lastHdr) === '') {
    return undefined;
  }
  for (const ws of worksheets) {
    if (
      resFindHeaderColumn(ws, unitHdr) > 0 &&
      resFindHeaderColumn(ws, firstHdr) > 0 &&
      resFindHeaderColumn(ws, lastHdr) > 0
    ) {
      return ws;
    }
  }
  return undefined;
}
