import { WorkbookRuntime } from '../workbook-runtime';
import {
  cleanTrim,
  colLetterToIndex,
  findHeaderColumnInRow,
  findHeaderRowWide,
  strCompare,
} from '../../utils/excel-common';
import { MATCH_GREEN, MATCH_RED } from '../../utils/macro-colors';
import { getStateAbbreviationProperty } from '../../utils/state-abbreviation';
import { WorksheetAdapter } from '../../utils/worksheet-adapter';

const SHEET_PROPERTY = 'Property';
const SHEET_MAIN = 'Main_Filter';

function writeResult(ws: WorksheetAdapter, row: number, col: string, isMatch: boolean): void {
  ws.setCol(row, col, isMatch ? 'TRUE' : 'FALSE');
  ws.setInterior(row, colLetterToIndex(col), isMatch ? MATCH_GREEN : MATCH_RED);
}

function writeFinal(ws: WorksheetAdapter, row: number, isAllMatch: boolean): void {
  ws.setCol(row, 'H', isAllMatch ? 'YES' : 'NO');
  ws.setInterior(row, colLetterToIndex('H'), isAllMatch ? MATCH_GREEN : MATCH_RED);
}

function writeNoMatch(ws: WorksheetAdapter, row: number): void {
  for (const c of ['B', 'C', 'D', 'E', 'F', 'G']) {
    writeResult(ws, row, c, false);
  }
  writeFinal(ws, row, false);
}

function compareAndWrite(
  ws: WorksheetAdapter,
  row: number,
  srcCol: string,
  voyCol: string,
  resultCol: string,
): boolean {
  const a = cleanTrim(ws.getCol(row, srcCol) ?? '');
  const b = cleanTrim(ws.getCol(row, voyCol) ?? '');
  const match = strCompare(a, b);
  writeResult(ws, row, resultCol, match);
  return match;
}

export function populatePropertyCodeKey(runtime: WorkbookRuntime): void {
  const ws = runtime.getSheet(SHEET_PROPERTY);
  const lastRow = ws.lastUsedRowInCol(colLetterToIndex('J'));
  for (let r = 7; r <= lastRow; r++) {
    ws.setCol(r, 'A', cleanTrim(ws.getCol(r, 'J') ?? ''));
  }
}

export function matchSourceVsVoyagerProperty(runtime: WorkbookRuntime): void {
  const ws = runtime.getSheet(SHEET_PROPERTY);
  const voyDict = new Map<string, number>();
  const lastVoyRow = ws.lastUsedRowInCol(colLetterToIndex('Q'));
  for (let r = 7; r <= lastVoyRow; r++) {
    const code = cleanTrim(ws.getCol(r, 'Q') ?? '');
    if (code !== '') {
      voyDict.set(code.toLowerCase(), r);
    }
  }

  const lastSrcRow = ws.lastUsedRowInCol(colLetterToIndex('A'));
  for (let r = 7; r <= lastSrcRow; r++) {
    const srcCode = cleanTrim(ws.getCol(r, 'A') ?? '').toLowerCase();
    if (srcCode === '' || !voyDict.has(srcCode)) {
      writeNoMatch(ws, r);
      continue;
    }
    const vRow = voyDict.get(srcCode)!;
    let allMatch = true;
    allMatch = compareAndWrite(ws, r, 'J', 'Q', 'B') && allMatch;
    allMatch = compareAndWrite(ws, r, 'K', 'R', 'C') && allMatch;
    allMatch = compareAndWrite(ws, r, 'L', 'S', 'D') && allMatch;
    allMatch = compareAndWrite(ws, r, 'M', 'T', 'E') && allMatch;
    allMatch = compareAndWrite(ws, r, 'N', 'U', 'F') && allMatch;
    allMatch = compareAndWrite(ws, r, 'O', 'V', 'G') && allMatch;
    writeFinal(ws, r, allMatch);
  }
}

export function populatePropertySummary(runtime: WorkbookRuntime): void {
  const ws = runtime.getSheet(SHEET_PROPERTY);
  const dict = new Set<string>();
  const lastRowJ = ws.lastUsedRowInCol(colLetterToIndex('J'));
  for (let r = 7; r <= lastRowJ; r++) {
    const code = cleanTrim(ws.getCol(r, 'J') ?? '');
    if (code !== '') {
      dict.add(code);
    }
  }
  ws.setCol(1, 'C', dict.size > 0 ? [...dict].join(', ') : '');
  ws.setCol(2, 'C', dict.size);
  const lastRowQ = ws.lastUsedRowInCol(colLetterToIndex('Q'));
  ws.setCol(3, 'C', ws.countNonEmptyInColumn(colLetterToIndex('Q'), 7, lastRowQ));
}

export function pullPropertyDataFromSecondFile(runtime: WorkbookRuntime): void {
  const wsFilter = runtime.getSheet(SHEET_MAIN);
  const wsTarget = runtime.getSheet(SHEET_PROPERTY);
  const filePath = cleanTrim(wsFilter.getCol(5, 'L') ?? '');
  if (filePath === '') {
    return;
  }
  if (!runtime.fs?.fileExists(filePath)) {
    runtime.notify('Second Property file not found.', 'warning');
    return;
  }

  let destRow = wsTarget.lastUsedRowInCol(colLetterToIndex('Q'));
  if (destRow < 7) {
    destRow = 7;
  } else {
    destRow += 1;
  }

  const wbSrc = runtime.fs.openWorkbook(filePath);
  try {
    for (const wsSrc of wbSrc.worksheets()) {
      const hdrRow = findHeaderRowWide(wsSrc, 'property');
      if (hdrRow === 0) {
        continue;
      }
      const lastSrcRow = wsSrc.lastUsedRowInCol(1);
      const colProp = findHeaderColumnInRow(wsSrc, hdrRow, 'property');
      const colName = findHeaderColumnInRow(wsSrc, hdrRow, 'name');
      const colAddr = findHeaderColumnInRow(wsSrc, hdrRow, 'address2');
      const colCity = findHeaderColumnInRow(wsSrc, hdrRow, 'city');
      const colState = findHeaderColumnInRow(wsSrc, hdrRow, 'state');
      const colZip = findHeaderColumnInRow(wsSrc, hdrRow, 'zip');
      if (colProp === 0 || colName === 0) {
        continue;
      }
      for (let r = hdrRow + 1; r <= lastSrcRow; r++) {
        if (cleanTrim(wsSrc.get(r, colProp) ?? '') === '') {
          continue;
        }
        wsTarget.setCol(destRow, 'Q', cleanTrim(wsSrc.get(r, colProp) ?? ''));
        wsTarget.setCol(destRow, 'R', cleanTrim(wsSrc.get(r, colName) ?? ''));
        wsTarget.setCol(destRow, 'S', cleanTrim(wsSrc.get(r, colAddr) ?? ''));
        wsTarget.setCol(destRow, 'T', cleanTrim(wsSrc.get(r, colCity) ?? ''));
        wsTarget.setCol(
          destRow,
          'U',
          getStateAbbreviationProperty(wsSrc.get(r, colState)),
        );
        wsTarget.setCol(destRow, 'V', cleanTrim(wsSrc.get(r, colZip) ?? ''));
        destRow += 1;
      }
    }
  } finally {
    wbSrc.close();
  }
}

function pullPropertyDataFromFolderPart1(runtime: WorkbookRuntime): boolean {
  const wsFilter = runtime.getSheet(SHEET_MAIN);
  const wsTarget = runtime.getSheet(SHEET_PROPERTY);
  wsTarget.setMergedRowValues(1, 'C', 'E', '');
  wsTarget.setMergedRowValues(2, 'C', 'E', '');
  wsTarget.setMergedRowValues(3, 'C', 'E', '');

  let lastClearRow = wsTarget.lastUsedRowInCol(colLetterToIndex('J'));
  if (lastClearRow < 7) {
    lastClearRow = 7;
  }
  wsTarget.clearColRangeContentsAndFormat('A', 'H', 7, lastClearRow);
  wsTarget.clearColRangeContentsAndFormat('J', 'O', 7, lastClearRow);
  wsTarget.clearColRangeContentsAndFormat('Q', 'V', 7, lastClearRow);

  let folderPath = cleanTrim(wsFilter.getCol(5, 'D') ?? '');
  if (folderPath === '') {
    runtime.notify('Invalid or missing Property Matrix Folder path.', 'warning');
    return false;
  }
  folderPath = runtime.pathHelpers.ensureTrailingSlash(folderPath);

  if (!runtime.fs) {
    runtime.notify('Upload the Property Matrix folder files for this property.', 'warning');
    return false;
  }

  if (!runtime.fs.directoryExists(folderPath)) {
    runtime.notify('Invalid Property Matrix folder path in D5:J5.', 'warning');
    return false;
  }

  let destRow = 7;
  const files = runtime.fs.listExcelFilesInDirectory(folderPath);
  for (const filePath of files) {
    const wbSrc = runtime.fs.openWorkbook(filePath);
    try {
      for (const wsSrc of wbSrc.worksheets()) {
        const hdrRow = findHeaderRowWide(wsSrc, 'property code');
        if (hdrRow === 0) {
          continue;
        }
        const lastSrcRow = wsSrc.lastUsedRowInCol(1);
        const colPropCode = findHeaderColumnInRow(wsSrc, hdrRow, 'property code');
        const colPropName = findHeaderColumnInRow(wsSrc, hdrRow, 'property name/description');
        const colAddr1 = findHeaderColumnInRow(wsSrc, hdrRow, 'property address 1');
        const colCity = findHeaderColumnInRow(wsSrc, hdrRow, 'property city');
        const colState = findHeaderColumnInRow(wsSrc, hdrRow, 'property state');
        const colZip = findHeaderColumnInRow(wsSrc, hdrRow, 'property zip');
        if (colPropCode === 0 || colPropName === 0) {
          continue;
        }
        for (let r = hdrRow + 1; r <= lastSrcRow; r++) {
          const code = cleanTrim(wsSrc.get(r, colPropCode) ?? '');
          const name = cleanTrim(wsSrc.get(r, colPropName) ?? '');
          if (code === '' || name === '') {
            continue;
          }
          wsTarget.setCol(destRow, 'J', wsSrc.get(r, colPropCode));
          wsTarget.setCol(destRow, 'K', wsSrc.get(r, colPropName));
          wsTarget.setCol(destRow, 'L', wsSrc.get(r, colAddr1));
          wsTarget.setCol(destRow, 'M', wsSrc.get(r, colCity));
          wsTarget.setCol(destRow, 'N', getStateAbbreviationProperty(wsSrc.get(r, colState)));
          wsTarget.setCol(destRow, 'O', wsSrc.get(r, colZip));
          destRow += 1;
        }
      }
    } finally {
      wbSrc.close();
    }
  }
  return true;
}

export function pullPropertyDataFromFolder(runtime: WorkbookRuntime): void {
  try {
    if (!pullPropertyDataFromFolderPart1(runtime)) {
      return;
    }
    pullPropertyDataFromSecondFile(runtime);
    populatePropertyCodeKey(runtime);
    matchSourceVsVoyagerProperty(runtime);
    populatePropertySummary(runtime);
    runtime.notify('Property Data validation completed successfully.', 'info');
  } catch (err) {
    runtime.notify(`Error: ${err instanceof Error ? err.message : String(err)}`, 'error');
  }
}

export function clearPropertyAllData(runtime: WorkbookRuntime, showMsg = true): void {
  const ws = runtime.getSheet(SHEET_PROPERTY);
  for (let i = 1; i <= 3; i++) {
    ws.setMergedRowValues(i, 'C', 'E', '');
  }
  let lastRow = ws.lastUsedRowInCol(colLetterToIndex('J'));
  if (lastRow < 7) {
    lastRow = 7;
  }
  ws.clearColRangeContentsAndFormat('A', 'H', 7, lastRow);
  ws.clearColRangeContentsAndFormat('J', 'O', 7, lastRow);
  ws.clearColRangeContentsAndFormat('Q', 'V', 7, lastRow);
  if (showMsg) {
    runtime.notify('Property sheet cleared successfully.', 'info');
  }
}

export function clearPropertyFilterData(runtime: WorkbookRuntime): void {
  const ws = runtime.getSheet(SHEET_MAIN);
  ws.setMergedRowValues(5, 'D', 'J', '');
  ws.setMergedRowValues(5, 'L', 'R', '');
}
