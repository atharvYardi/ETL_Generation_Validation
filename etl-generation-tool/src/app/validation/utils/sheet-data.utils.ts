import { colLetterToIndex, cleanTrim } from './excel-common';
import { REALPAGE_MODULE_SHEET_LAYOUTS } from './module-sheet-layouts';
import type { WorksheetAdapter } from './worksheet-adapter';

const DATA_START_ROW = 7;

/** Whether a module result sheet has rows to show or export (row 7+). */
export function moduleSheetHasData(ws: WorksheetAdapter, moduleId: string): boolean {
  const layout = REALPAGE_MODULE_SHEET_LAYOUTS.find((l) => l.moduleId === moduleId);
  if (!layout) {
    return ws.countAFromRow(DATA_START_ROW) > 0;
  }

  for (const section of layout.sections) {
    const startCol = colLetterToIndex(section.startCol);
    const endCol = colLetterToIndex(section.endCol);
    for (let c = startCol; c <= endCol; c++) {
      const last = ws.lastUsedRowInCol(c);
      for (let r = DATA_START_ROW; r <= last; r++) {
        if (cleanTrim(String(ws.get(r, c) ?? '')) !== '') {
          return true;
        }
      }
    }
  }

  if (moduleId === 'charge-prepay') {
    return ws.countNonEmptyFromRow(DATA_START_ROW, 1) > 0;
  }

  return ws.countAFromRow(DATA_START_ROW) > 0;
}
