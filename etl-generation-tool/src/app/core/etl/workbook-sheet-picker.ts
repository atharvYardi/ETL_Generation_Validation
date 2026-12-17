import { SheetGrid } from './sheet-grid';
import { SourceBook } from './source-book';

export interface SheetNameHints {
  bonus?: RegExp[];
  penalty?: RegExp[];
}

/** Points from worksheet tab title (e.g. prefer "Totals by Resident", skip "Index"). */
export function sheetNameScore(sheetName: string, hints: SheetNameHints = {}): number {
  const low = sheetName.toLowerCase();
  let score = 0;
  for (const re of hints.bonus ?? []) {
    if (re.test(low)) score += 5;
  }
  for (const re of hints.penalty ?? []) {
    if (re.test(low)) score -= 12;
  }
  return score;
}

/** Non-empty rows in `keyCol` strictly below the header row (proxy for "this sheet has data"). */
export function dataRowCountAfterHeader(g: SheetGrid, headerRow: number, keyCol: number): number {
  if (headerRow <= 0 || keyCol <= 0) return 0;
  const last = g.lastRowInColumn(keyCol);
  return Math.max(0, last - headerRow);
}

/**
 * Score every worksheet in the workbook and return the best match.
 * Tie-break: more data rows below the header, then earlier tab order.
 */
export function pickBestWorksheet<T>(
  book: SourceBook,
  scoreSheet: (grid: SheetGrid, sheetName: string, index: number) => { score: number; dataRows: number; detail: T } | null,
): { grid: SheetGrid; sheetName: string; detail: T } | null {
  let best: { grid: SheetGrid; sheetName: string; score: number; dataRows: number; detail: T } | null = null;
  for (let i = 0; i < book.sheetNames.length; i++) {
    const sheetName = book.sheetNames[i];
    const grid = book.sheetAt(i);
    if (!grid) continue;
    const hit = scoreSheet(grid, sheetName, i);
    if (!hit) continue;
    if (!best || hit.score > best.score || (hit.score === best.score && hit.dataRows > best.dataRows)) {
      best = { grid, sheetName, ...hit };
    }
  }
  if (!best) return null;
  return { grid: best.grid, sheetName: best.sheetName, detail: best.detail };
}