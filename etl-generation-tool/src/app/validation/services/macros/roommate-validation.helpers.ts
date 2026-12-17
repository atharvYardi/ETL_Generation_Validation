import { colLetterToIndex } from '../../utils/excel-common';
import { MATCH_GREEN, MATCH_RED } from '../../utils/macro-colors';
import { WorksheetAdapter } from '../../utils/worksheet-adapter';
import { WorkbookRuntime } from '../workbook-runtime';

const SHEET_ROOMMATE = 'Roommate';

export function clearRoommateValidation(runtime: WorkbookRuntime, showMsg = true): void {
  const wsVal = runtime.getSheet(SHEET_ROOMMATE);
  for (let i = 1; i <= 3; i++) {
    wsVal.setMergedRowValues(i, 'B', 'C', '');
  }
  let lastRow = wsVal.lastUsedRowInCol(colLetterToIndex('A'));
  if (lastRow < 7) {
    lastRow = 7;
  }
  const skip = new Set([5, 7, 11, 12]);
  for (let col = 1; col <= 16; col++) {
    if (skip.has(col)) {
      continue;
    }
    for (let row = 7; row <= lastRow; row++) {
      wsVal.set(row, col, null);
      wsVal.clearInteriorCell(row, col);
    }
  }
  if (showMsg) {
    runtime.notify('Roommate Validation sheet cleared successfully.', 'info');
  }
}

export function applyRoommateFormulas(
  runtime: WorkbookRuntime,
  wsRoommate: WorksheetAdapter,
  lastRowSource: number,
  lastRowVoy: number,
): void {
  let lastValRow = lastRowSource;
  if (lastValRow < 7) {
    lastValRow = 7;
  }

  runtime.refreshFormulaEngine();
  runtime.setFormulaFillDown(
    SHEET_ROOMMATE,
    colLetterToIndex('B'),
    7,
    lastValRow,
    `=IF(H7="","",ISNUMBER(MATCH(H7,$N$7:$N$${lastRowVoy},0)))`,
  );
  runtime.setFormulaFillDown(
    SHEET_ROOMMATE,
    colLetterToIndex('C'),
    7,
    lastValRow,
    `=IF(B7=FALSE,FALSE,I7=INDEX($O$7:$O$${lastRowVoy},MATCH(H7,$N$7:$N$${lastRowVoy},0)))`,
  );
  runtime.setFormulaFillDown(
    SHEET_ROOMMATE,
    colLetterToIndex('D'),
    7,
    lastValRow,
    `=IF(B7=FALSE,FALSE,J7=INDEX($P$7:$P$${lastRowVoy},MATCH(A7,$M$7:$M$${lastRowVoy},0)))`,
  );

  wsRoommate.applyBooleanConditionalFormat(7, 2, lastValRow, 4, MATCH_GREEN, MATCH_RED);

  wsRoommate.setCol(
    2,
    'B',
    lastRowSource >= 7
      ? wsRoommate.countNonEmptyInColumn(colLetterToIndex('J'), 7, lastRowSource)
      : 0,
  );
  wsRoommate.setCol(
    3,
    'B',
    lastRowVoy >= 7 ? wsRoommate.countNonEmptyInColumn(colLetterToIndex('P'), 7, lastRowVoy) : 0,
  );
}
