import { SheetGrid } from '../sheet-grid';
import { cleanString } from './realpage-utils';

/**
 * Header lookups of the RealPage Roommate.bas / Resident.bas macros (NormalizeHeaderForMatch, FindHeaderColumnSmartExact,
 * FindHeaderColumnSmartPartial). They read `.Text` (what Excel displays) and, for a merged cell, the text of its first cell.
 */

/** NormalizeHeaderForMatch: CleanString, en/em dashes to "-", spaces and "/" removed, upper-case. */
export function normalizeHeaderForMatch(s: string): string {
  const t = cleanString(s).replace(/[\u2013\u2014]/g, '-');
  return t.replace(/ /g, '').replace(/\//g, '').toUpperCase();
}

/** `Cells(r, Columns.Count).End(xlToLeft).Column`: 1 for an empty row. */
const lastColumn = (g: SheetGrid, r: number): number => Math.max(1, g.lastColInRow(r));

const textOf = (g: SheetGrid, r: number, c: number): string => (r < 1 || c < 1 ? '' : g.text(r, c));

function anchorText(g: SheetGrid, r: number, c: number): string {
  const [ar, ac] = g.mergeAnchor(r, c);
  return g.text(ar, ac);
}

/** FindHeaderColumnSmartExact: the cell alone, or the cell + the cell below it, equals the header (normalised). 0 when not found. */
export function smartExactColumn(g: SheetGrid, headerName: string, rowStart = 1, rowEnd = 20): number {
  const headerNorm = normalizeHeaderForMatch(headerName);
  for (let r = rowStart; r <= rowEnd; r++) {
    if (r < 1) continue;
    const lastCol = lastColumn(g, r);
    for (let c = 1; c <= lastCol; c++) {
      const textVal = cleanString(anchorText(g, r, c));
      const nextVal = cleanString(textOf(g, r + 1, c));
      if (normalizeHeaderForMatch(textVal) === headerNorm || normalizeHeaderForMatch(textVal + nextVal) === headerNorm) return c;
    }
  }
  return 0;
}

/** FindHeaderColumnSmartPartial: cell + " " + the cell below it contains the header (case-insensitive). 0 when not found. */
export function smartPartialColumn(g: SheetGrid, headerName: string, rowStart = 1, rowEnd = 20): number {
  const headerClean = cleanString(headerName).toLowerCase();
  for (let r = rowStart; r <= rowEnd; r++) {
    if (r < 1) continue;
    const lastCol = lastColumn(g, r);
    for (let c = 1; c <= lastCol; c++) {
      const combined = `${cleanString(anchorText(g, r, c))} ${cleanString(textOf(g, r + 1, c))}`.toLowerCase();
      if (combined.includes(headerClean)) return c;
    }
  }
  return 0;
}

/** `Cells.Find(What, LookIn:=xlValues, LookAt:=xlPart).Row`: first cell, row by row, whose text contains `what` (case-insensitive); 0 when none. */
export function findPartRow(g: SheetGrid, what: string): number {
  const w = what.toLowerCase();
  for (let r = 1; r <= g.maxRow; r++) {
    for (let c = 1; c <= g.maxCol; c++) {
      if (!g.isEmpty(r, c) && g.text(r, c).toLowerCase().includes(w)) return r;
    }
  }
  return 0;
}
