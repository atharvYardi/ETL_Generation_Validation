import { colLetterToIndex } from '../../utils/excel-common';
import { MATCH_GREEN, MATCH_RED } from '../../utils/macro-colors';
import { WorksheetAdapter } from '../../utils/worksheet-adapter';
import { WorkbookRuntime } from '../workbook-runtime';

const SHEET_RESIDENT = 'Resident';

export function clearResidentValidation(runtime: WorkbookRuntime, showMsg = true): void {
  const wsVal = runtime.getSheet(SHEET_RESIDENT);
  for (let i = 1; i <= 3; i++) {
    wsVal.setMergedRowValues(i, 'C', 'D', '');
  }
  let lastRow = wsVal.lastUsedRowInCol(colLetterToIndex('A'));
  if (lastRow < 7) {
    lastRow = 7;
  }
  for (let col = 1; col <= 25; col++) {
    if (col === 10 || col === 18) {
      continue;
    }
    for (let row = 7; row <= lastRow; row++) {
      wsVal.set(row, col, null);
      wsVal.clearInteriorCell(row, col);
    }
  }
  if (showMsg) {
    runtime.notify('Resident Validation sheet cleared successfully.', 'info');
  }
}

export function applyResidentValidationFormulas(
  runtime: WorkbookRuntime,
  wsVal: WorksheetAdapter,
  /** `sortSides: false` keeps the row layout as it is (rows already aligned side by side). */
  options: { sortSides?: boolean } = {},
): void {
  const lastRowK = wsVal.lastUsedRowInCol(colLetterToIndex('K'));
  const lastRowS = wsVal.lastUsedRowInCol(colLetterToIndex('S'));
  let lastValFormulaRow = Math.max(lastRowK, lastRowS);
  if (lastValFormulaRow < 7) {
    lastValFormulaRow = 7;
  }

  if (options.sortSides !== false) {
    if (lastRowK >= 7) {
      wsVal.sortRowsByColumn(7, lastRowK, colLetterToIndex('K'), 11, 17, true);
    }
    if (lastRowS >= 7) {
      wsVal.sortRowsByColumn(7, lastRowS, colLetterToIndex('S'), 19, 25, true);
    }
  }

  runtime.refreshFormulaEngine();
  const lastRowS2 = wsVal.lastUsedRowInCol(colLetterToIndex('S'));

  runtime.setFormulaFillDown(
    SHEET_RESIDENT,
    colLetterToIndex('A'),
    7,
    lastValFormulaRow,
    `=IF(K7="","",ISNUMBER(MATCH(K7,$S$7:$S$${lastRowS2},0)))`,
  );
  runtime.setFormulaFillDown(
    SHEET_RESIDENT,
    colLetterToIndex('B'),
    7,
    lastValFormulaRow,
    `=IF(A7=FALSE,FALSE,L7=INDEX($T$7:$T$${lastRowS2},MATCH(K7,$S$7:$S$${lastRowS2},0)))`,
  );
  runtime.setFormulaFillDown(
    SHEET_RESIDENT,
    colLetterToIndex('C'),
    7,
    lastValFormulaRow,
    `=IF(A7=FALSE,FALSE,M7=INDEX($U$7:$U$${lastRowS2},MATCH(K7,$S$7:$S$${lastRowS2},0)))`,
  );
  runtime.setFormulaFillDown(
    SHEET_RESIDENT,
    colLetterToIndex('D'),
    7,
    lastValFormulaRow,
    `=IF(A7=FALSE,FALSE,N7=INDEX($V$7:$V$${lastRowS2},MATCH(K7,$S$7:$S$${lastRowS2},0)))`,
  );
  runtime.setFormulaFillDown(
    SHEET_RESIDENT,
    colLetterToIndex('E'),
    7,
    lastValFormulaRow,
    `=IF(A7=FALSE,FALSE,O7=INDEX($W$7:$W$${lastRowS2},MATCH(K7,$S$7:$S$${lastRowS2},0)))`,
  );
  runtime.setFormulaFillDown(
    SHEET_RESIDENT,
    colLetterToIndex('F'),
    7,
    lastValFormulaRow,
    `=IF(A7=FALSE,FALSE,P7=INDEX($X$7:$X$${lastRowS2},MATCH(K7,$S$7:$S$${lastRowS2},0)))`,
  );
  runtime.setFormulaFillDown(
    SHEET_RESIDENT,
    colLetterToIndex('G'),
    7,
    lastValFormulaRow,
    `=IF(A7=FALSE,FALSE,Q7=INDEX($Y$7:$Y$${lastRowS2},MATCH(K7,$S$7:$S$${lastRowS2},0)))`,
  );
  runtime.setFormulaFillDown(
    SHEET_RESIDENT,
    colLetterToIndex('H'),
    7,
    lastValFormulaRow,
    '=IF(COUNTIF(A7:G7,FALSE)=0,"Yes","No")',
  );

  wsVal.applyBooleanConditionalFormat(7, 1, lastValFormulaRow, 7, MATCH_GREEN, MATCH_RED);
  for (let r = 7; r <= lastValFormulaRow; r++) {
    const h = wsVal.getCol(r, 'H');
    if (h === 'Yes') {
      wsVal.setInterior(r, colLetterToIndex('H'), MATCH_GREEN);
    } else if (h === 'No') {
      wsVal.setInterior(r, colLetterToIndex('H'), MATCH_RED);
    }
  }

  const lastRowL = wsVal.lastUsedRowInCol(colLetterToIndex('L'));
  const lastRowT = wsVal.lastUsedRowInCol(colLetterToIndex('T'));
  wsVal.setCol(2, 'C', lastRowL >= 7 ? wsVal.countNonEmptyInColumn(colLetterToIndex('L'), 7, lastRowL) : 0);
  wsVal.setCol(3, 'C', lastRowT >= 7 ? wsVal.countNonEmptyInColumn(colLetterToIndex('T'), 7, lastRowT) : 0);
}
