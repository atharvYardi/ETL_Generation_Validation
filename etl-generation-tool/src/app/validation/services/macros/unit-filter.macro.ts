import {
  cleanTrim,
  colLetterToIndex,
  EXCEL_GREEN_RGB,
  EXCEL_RED_RGB,
  strCompare,
  vbaIsNumeric,
  vbaToNumber,
  vbaVal,
} from '../../utils/excel-common';
import { CellValue, WorksheetAdapter } from '../../utils/worksheet-adapter';
import { WorkbookRuntime } from '../workbook-runtime';

const SOURCE_NAMES = [
  'Unit',
  'Building ID',
  'Address',
  'Unit Type',
  'Rent',
  'Sqft',
  'Room',
  'Baths',
] as const;

const NUMERIC_COLS = new Set(['Rent', 'Sqft', 'Room', 'Baths']);

const COL_V = colLetterToIndex('V');
const COL_M = colLetterToIndex('M');

type TmpCol = CellValue[];

function appendToArray(existing: TmpCol | undefined, val: CellValue): TmpCol {
  if (!existing) {
    return [val];
  }
  return [...existing, val];
}

export function cleanUnitCode(uCode: string): string {
  let s = uCode.replace(/\s+/g, '-');
  s = s.replace(/[^A-Za-z0-9-]/g, '');
  s = s.replace(/-+/g, '-');
  while (s.startsWith('-')) {
    s = s.slice(1);
  }
  while (s.endsWith('-')) {
    s = s.slice(0, -1);
  }
  return s;
}

export function findHeaderColumnContains(
  ws: WorksheetAdapter,
  keyword: string,
  headerRowStart = 1,
  headerRowEnd = 20,
): number {
  let maxLastCol = 1;
  for (let r = headerRowStart; r <= headerRowEnd; r++) {
    maxLastCol = Math.max(maxLastCol, ws.lastColInRow(r));
  }

  const kw = cleanTrim(keyword);

  for (let r = headerRowStart; r <= headerRowEnd; r++) {
    for (let c = 1; c <= maxLastCol; c++) {
      const raw = ws.get(r, c);
      if (raw === null || raw === undefined) {
        continue;
      }
      let cellText = String(raw).replace(/\r|\n/g, '');
      cellText = cleanTrim(cellText);
      if (cellText.toLowerCase().includes(kw.toLowerCase())) {
        return c;
      }
    }
  }
  return 0;
}

export function getNumericPartUnit(val: unknown): CellValue {
  let txt = cleanTrim(val);
  if (txt === '') {
    return '';
  }
  txt = txt.replace(/,/g, '');
  if (vbaIsNumeric(txt)) {
    const n = vbaToNumber(txt);
    if (n === Math.trunc(n)) {
      return Math.trunc(n);
    }
    return n;
  }
  return '';
}

export function cleanAddressPart(addr: string): string {
  let s = addr.trim();
  while (s.length > 0 && ',.;:-#'.includes(s.slice(-1))) {
    s = s.slice(0, -1).trim();
  }
  while (s.includes('  ')) {
    s = s.replace(/  /g, ' ');
  }
  return s;
}

function findPropertyNameInSheet(ws: WorksheetAdapter): string | null {
  const lastCol = ws.lastColInRow(2);
  if (lastCol >= 1) {
    for (let c = 1; c <= lastCol; c++) {
      if (cleanTrim(ws.get(2, c)) !== '') {
        return String(ws.get(2, c));
      }
    }
  }
  return null;
}

function findPropertyName(wbSheets: Map<string, WorksheetAdapter>): string | null {
  const unitWs = wbSheets.get('Unit');
  if (unitWs) {
    const name = findPropertyNameInSheet(unitWs);
    if (name) {
      return name;
    }
  }
  const first = wbSheets.values().next().value as WorksheetAdapter | undefined;
  if (first) {
    const name = findPropertyNameInSheet(first);
    if (name) {
      return name;
    }
  }
  for (const ws of wbSheets.values()) {
    const name = findPropertyNameInSheet(ws);
    if (name) {
      return name;
    }
  }
  return null;
}

function findUnitHeaderCell(wbSheets: Map<string, WorksheetAdapter>): { row: number; col: number; ws: WorksheetAdapter } | null {
  for (const ws of wbSheets.values()) {
    const bounds = ws.usedRangeBounds();
    if (!bounds) {
      continue;
    }
    for (let r = bounds.r1; r <= bounds.r2; r++) {
      for (let c = bounds.c1; c <= bounds.c2; c++) {
        if (cleanTrim(ws.get(r, c)) === '') {
          continue;
        }
        if (strCompare(cleanTrim(ws.get(r, c)), 'Unit')) {
          return { row: r, col: c, ws };
        }
      }
    }
  }
  return null;
}

function isFooterRow(dataSheet: WorksheetAdapter, r: number, lastUsedCol: number, usedColStart: number): boolean {
  for (let chkColF = usedColStart; chkColF <= lastUsedCol; chkColF++) {
    const chkTxtF = cleanTrim(dataSheet.get(r, chkColF));
    if (chkTxtF !== '') {
      const lower = chkTxtF.toLowerCase();
      if (lower.includes('total') || lower.includes('units:')) {
        return true;
      }
    }
  }
  return false;
}

function importUnitTableFromHeaderSheet(
  dataSheet: WorksheetAdapter,
  unitHeaderRow: number,
  unitCol: number,
  wsUnit: WorksheetAdapter,
): number {
  const headerCols: number[] = SOURCE_NAMES.map(() => 0);
  for (let i = 0; i < SOURCE_NAMES.length; i++) {
    const found = dataSheet.findWhole(SOURCE_NAMES[i]);
    headerCols[i] = found ? found.col : 0;
  }

  const dataStartRow = unitHeaderRow + 1;
  let dataLastRow = dataSheet.lastUsedRowInCol(unitCol);
  const lastAnywhere = dataSheet.findLastUsedRow();
  if (lastAnywhere > dataLastRow) {
    dataLastRow = lastAnywhere;
  }

  const tmpCols: (TmpCol | undefined)[] = SOURCE_NAMES.map(() => undefined);
  let outIndex = 0;

  const bounds = dataSheet.usedRangeBounds();
  const usedColStart = bounds?.c1 ?? 1;
  const lastUsedCol = bounds?.c2 ?? dataSheet.lastColInRow(unitHeaderRow);

  for (let r = dataStartRow; r <= dataLastRow; r++) {
    if (isFooterRow(dataSheet, r, lastUsedCol, usedColStart)) {
      break;
    }

    const unitVal = cleanTrim(dataSheet.get(r, unitCol));
    if (unitVal === '') {
      continue;
    }

    let anyOther = false;
    for (let i = 1; i < SOURCE_NAMES.length; i++) {
      if (headerCols[i] !== 0 && cleanTrim(dataSheet.get(r, headerCols[i])) !== '') {
        anyOther = true;
        break;
      }
    }

    if (!anyOther) {
      continue;
    }

    outIndex++;
    for (let i = 0; i < SOURCE_NAMES.length; i++) {
      if (headerCols[i] !== 0) {
        const rawVal = dataSheet.get(r, headerCols[i]);
        const cellVal = cleanTrim(rawVal);
        if (NUMERIC_COLS.has(SOURCE_NAMES[i])) {
          let tmp = cellVal.replace(/,/g, '');
          if (tmp !== '') {
            if (vbaIsNumeric(tmp)) {
              const nVal = vbaToNumber(tmp);
              tmpCols[i] = appendToArray(tmpCols[i], nVal);
            } else {
              const nVal = vbaVal(tmp);
              if (nVal !== 0) {
                tmpCols[i] = appendToArray(tmpCols[i], Math.trunc(nVal));
              } else {
                tmpCols[i] = appendToArray(tmpCols[i], '');
              }
            }
          } else {
            tmpCols[i] = appendToArray(tmpCols[i], '');
          }
        } else {
          tmpCols[i] = appendToArray(tmpCols[i], cellVal);
        }
      } else {
        tmpCols[i] = appendToArray(tmpCols[i], '');
      }
    }
  }

  if (outIndex === 0) {
    for (let i = 0; i < SOURCE_NAMES.length; i++) {
      const targetCol = COL_V + i;
      wsUnit.clearContents({ r1: 7, c1: targetCol, r2: 10000, c2: targetCol });
    }
  } else {
    for (let i = 0; i < SOURCE_NAMES.length; i++) {
      const targetCol = COL_V + i;
      const srcArr = tmpCols[i];
      for (let k = 0; k < outIndex; k++) {
        const val = srcArr && k < srcArr.length ? srcArr[k] : '';
        wsUnit.set(7 + k, targetCol, val ?? '');
      }
    }
  }

  return outIndex;
}

function writeUnitCountC3(wsUnit: WorksheetAdapter, outIndex: number): void {
  let unitCount: number;
  if (outIndex > 0) {
    unitCount = outIndex;
  } else {
    const lastRowT = wsUnit.lastUsedRowInCol(COL_V);
    if (lastRowT < 7) {
      unitCount = 0;
    } else {
      unitCount = wsUnit.countNonEmptyInColumn(COL_V, 7, lastRowT);
    }
  }
  wsUnit.clearContents({ r1: 3, c1: 3, r2: 3, c2: 5 });
  wsUnit.set(3, 3, unitCount);
}

async function pullSecondComplianceReport(
  runtime: WorkbookRuntime,
  wsUnit: WorksheetAdapter,
  filePath2Key: string,
): Promise<void> {
  const wbExt2 = await runtime.openWorkbookFromPath(filePath2Key);
  if (!wbExt2) {
    return;
  }

  try {
    const wsMap = wbExt2.get('AMI & Unit Type Mapping');
    if (!wsMap) {
      runtime.userMessage("'AMI & Unit Type Mapping' sheet not found in second report.", 'exclamation');
      return;
    }

    const unitCodeCol = findHeaderColumnContains(wsMap, 'Unit Code');
    const colUT = findHeaderColumnContains(wsMap, 'Voyager Unit Type');
    const colRent = findHeaderColumnContains(wsMap, 'Market Unit Rent');
    const colSQFT = findHeaderColumnContains(wsMap, 'Unit Square Footage');
    const colBeds = findHeaderColumnContains(wsMap, 'Bedroom Size');
    const colBath = findHeaderColumnContains(wsMap, 'Bathroom Size');
    const colAddr = findHeaderColumnContains(wsMap, 'Unit Address with City, State, and ZIP');
    const colMapBldgID = findHeaderColumnContains(wsMap, 'Voyager Building ID');

    if (unitCodeCol === 0 || colUT === 0 || colMapBldgID === 0) {
      runtime.userMessage('Required columns missing in AMI & Unit Type Mapping sheet.', 'critical');
      return;
    }

    const lastMapRow = wsMap.lastUsedRowInCol(unitCodeCol);
    let destRow = 7;

    const bldgDict = new Map<string, string>();
    const bldgCityDict = new Map<string, string>();

    const wsBldg = wbExt2.get('Building Info');
    if (wsBldg) {
      const colBldgID = findHeaderColumnContains(wsBldg, 'Voyager Building ID');
      const colBldgAddr = findHeaderColumnContains(wsBldg, 'Building Address');
      const colBldgCity = findHeaderColumnContains(wsBldg, 'Building City');

      if (colBldgID > 0) {
        const lastBldgRow = wsBldg.lastUsedRowInCol(colBldgID);
        for (let rB = 2; rB <= lastBldgRow; rB++) {
          const bldgID = cleanTrim(wsBldg.get(rB, colBldgID));
          const bldgAddr = colBldgAddr > 0 ? cleanTrim(wsBldg.get(rB, colBldgAddr)) : '';
          const bldgCity = colBldgCity > 0 ? cleanTrim(wsBldg.get(rB, colBldgCity)) : '';

          if (bldgID !== '') {
            if (bldgAddr !== '' && !bldgDict.has(bldgID)) {
              bldgDict.set(bldgID, bldgAddr);
            }
            if (bldgCity !== '' && !bldgCityDict.has(bldgID)) {
              bldgCityDict.set(bldgID, bldgCity);
            }
          }
        }
      }
    }

    const colM = COL_M;
    const colN = colLetterToIndex('N');
    const colO = colLetterToIndex('O');
    const colP = colLetterToIndex('P');
    const colQ = colLetterToIndex('Q');
    const colR = colLetterToIndex('R');
    const colS = colLetterToIndex('S');
    const colT = colLetterToIndex('T');

    for (let r2 = 2; r2 <= lastMapRow; r2++) {
      if (cleanTrim(wsMap.get(r2, unitCodeCol)) === '') {
        continue;
      }

      const unitCode = cleanUnitCode(cleanTrim(wsMap.get(r2, unitCodeCol)));
      wsUnit.set(destRow, colM, unitCode);

      const cleanUnit = String(wsUnit.get(destRow, colM) ?? '').replace(/ /g, '');
      const mapBldgID = cleanTrim(wsMap.get(r2, colMapBldgID));
      wsUnit.set(destRow, colN, mapBldgID);

      let rawAddress = colAddr > 0 ? cleanTrim(wsMap.get(r2, colAddr)) : '';

      if (rawAddress !== '') {
        let cityPos = 0;
        if (bldgCityDict.has(mapBldgID)) {
          const bldgCity = bldgCityDict.get(mapBldgID)!;
          cityPos = rawAddress.toLowerCase().indexOf(bldgCity.toLowerCase()) + 1;
        }

        if (cityPos > 0) {
          wsUnit.set(destRow, colO, cleanAddressPart(rawAddress.slice(0, cityPos - 1)));
        } else {
          const commaPos = rawAddress.indexOf(',') + 1;
          const unitPos =
            rawAddress.toLowerCase().indexOf(cleanUnit.toLowerCase()) + 1;

          if (unitPos > 0 && commaPos > 0 && unitPos > commaPos) {
            wsUnit.set(
              destRow,
              colO,
              cleanAddressPart(rawAddress.slice(0, unitPos + cleanUnit.length - 1)),
            );
          } else if (commaPos > 0) {
            wsUnit.set(destRow, colO, cleanAddressPart(rawAddress.slice(0, commaPos - 1)));
          } else {
            wsUnit.set(destRow, colO, rawAddress);
          }
        }
      } else if (bldgDict.has(mapBldgID)) {
        wsUnit.set(destRow, colO, `${bldgDict.get(mapBldgID)} #${cleanUnit}`);
      } else {
        wsUnit.set(destRow, colO, `#${cleanUnit}`);
      }

      wsUnit.set(destRow, colP, cleanTrim(wsMap.get(r2, colUT)));
      if (colRent > 0) {
        wsUnit.set(destRow, colQ, getNumericPartUnit(wsMap.get(r2, colRent)));
      }
      if (colSQFT > 0) {
        wsUnit.set(destRow, colR, getNumericPartUnit(wsMap.get(r2, colSQFT)));
      }
      if (colBeds > 0) {
        wsUnit.set(destRow, colS, getNumericPartUnit(wsMap.get(r2, colBeds)));
      }
      if (colBath > 0) {
        wsUnit.set(destRow, colT, getNumericPartUnit(wsMap.get(r2, colBath)));
      }

      destRow++;
    }

    const lastRowL = wsUnit.lastUsedRowInCol(colM);
    let unitCount2: number;
    if (lastRowL < 7) {
      unitCount2 = 0;
    } else {
      unitCount2 = wsUnit.countNonEmptyInColumn(colM, 7, lastRowL);
    }
    wsUnit.clearContents({ r1: 2, c1: 3, r2: 2, c2: 5 });
    wsUnit.set(2, 3, unitCount2);
  } finally {
    /* external workbook discarded */
  }
}

export function compareUnitSourceVsVoyager(wsUnit: WorksheetAdapter): void {
  wsUnit.clearContents({ r1: 7, c1: 1, r2: 10000, c2: 1 });

  const colM = COL_M;
  const lastSrcRow = wsUnit.lastUsedRowInCol(colM);

  for (let srcRow = 7; srcRow <= lastSrcRow; srcRow++) {
    const key = cleanTrim(wsUnit.get(srcRow, colM));
    if (key !== '') {
      wsUnit.set(srcRow, 1, key);
    }
  }

  const dictVoy = new Map<string, number>();
  const lastVoyRow = wsUnit.lastUsedRowInCol(COL_V);
  for (let voyRow = 7; voyRow <= lastVoyRow; voyRow++) {
    const key = cleanTrim(wsUnit.get(voyRow, COL_V));
    if (key !== '') {
      dictVoy.set(key, voyRow);
    }
  }

  for (let srcRow = 7; srcRow <= lastSrcRow; srcRow++) {
    const key = cleanTrim(wsUnit.get(srcRow, 1));
    if (key === '') {
      continue;
    }

    if (dictVoy.has(key)) {
      const voyRow = dictVoy.get(key)!;
      for (let i = 0; i < 8; i++) {
        const srcVal = cleanTrim(wsUnit.get(srcRow, 13 + i));
        const voyVal = cleanTrim(wsUnit.get(voyRow, 22 + i));
        const match = srcVal === voyVal;
        wsUnit.set(srcRow, 2 + i, match);
        wsUnit.setInteriorColor(srcRow, 2 + i, match ? EXCEL_GREEN_RGB : EXCEL_RED_RGB);
      }
    } else {
      for (let i = 2; i <= 9; i++) {
        wsUnit.set(srcRow, i, false);
        wsUnit.setInteriorColor(srcRow, i, EXCEL_RED_RGB);
      }
    }
  }

  const lastCheckRow = wsUnit.lastUsedRowInCol(1);
  for (let checkRow = 7; checkRow <= lastCheckRow; checkRow++) {
    let isAllTrue = true;
    for (let c = 2; c <= 9; c++) {
      if (wsUnit.get(checkRow, c) !== true) {
        isAllTrue = false;
        break;
      }
    }
    if (isAllTrue) {
      wsUnit.set(checkRow, 10, 'YES');
      wsUnit.setInteriorColor(checkRow, 10, EXCEL_GREEN_RGB);
    } else {
      wsUnit.set(checkRow, 10, 'NO');
      wsUnit.setInteriorColor(checkRow, 10, EXCEL_RED_RGB);
    }
  }
}

export async function pullUnitDataFromFilterFile(runtime: WorkbookRuntime): Promise<void> {
  try {
    const wsFilter = runtime.getSheet('Filter');
    const wsUnit = runtime.getSheet('Unit');

    const filePathKey = cleanTrim(wsFilter.get(8, colLetterToIndex('L')));
    if (!filePathKey) {
      runtime.userMessage('Invalid or missing Voyager Unit Directory Report path.', 'exclamation');
      return;
    }

    const filePath2Key = cleanTrim(wsFilter.get(8, colLetterToIndex('D')));
    if (!filePath2Key) {
      runtime.userMessage('Invalid or missing Compliance Workbook Report path.', 'exclamation');
      return;
    }

    const wbExt = await runtime.openWorkbookFromPath(filePathKey);
    if (!wbExt) {
      return;
    }

    const propName = findPropertyName(wbExt);
    if (propName) {
      wsUnit.clearContents({ r1: 1, c1: 3, r2: 1, c2: 5 });
      wsUnit.set(1, 3, propName);
    } else {
      runtime.userMessage('No non-empty value found in row 2 of the external file.', 'exclamation');
    }

    const unitHeader = findUnitHeaderCell(wbExt);
    let outIndex = 0;
    if (unitHeader) {
      outIndex = importUnitTableFromHeaderSheet(
        unitHeader.ws,
        unitHeader.row,
        unitHeader.col,
        wsUnit,
      );
      writeUnitCountC3(wsUnit, outIndex);
    } else {
      runtime.userMessage(
        'Unit header not found. Falling back to legacy import (may import summary rows).',
        'exclamation',
      );
    }

    await pullSecondComplianceReport(runtime, wsUnit, filePath2Key);

    compareUnitSourceVsVoyager(wsUnit);

    runtime.userMessage('Unit Data validation completed successfully.', 'info');
  } catch (err) {
    const msg = err instanceof Error ? err.message : String(err);
    runtime.userMessage(`An error occurred: ${msg}`, 'critical');
  }
}

export function clearUnitAllData(runtime: WorkbookRuntime): void {
  const ws = runtime.getSheet('Unit');

  ws.fillRangeValues(1, 3, 1, 5, '');
  ws.fillRangeValues(2, 3, 2, 5, '');
  ws.fillRangeValues(3, 3, 3, 5, '');

  let lastRow = ws.lastUsedRowInCol(1);
  if (lastRow < 7) {
    lastRow = 7;
  }

  ws.clearContents({ r1: 7, c1: 1, r2: lastRow, c2: 11 });
  ws.clearContents({ r1: 7, c1: COL_M, r2: lastRow, c2: colLetterToIndex('T') });
  ws.clearContents({ r1: 7, c1: COL_V, r2: lastRow, c2: colLetterToIndex('AC') });

  ws.clearInterior({ r1: 7, c1: 1, r2: lastRow, c2: 11 });
  ws.clearInterior({ r1: 7, c1: COL_M, r2: lastRow, c2: colLetterToIndex('T') });
  ws.clearInterior({ r1: 7, c1: COL_V, r2: lastRow, c2: colLetterToIndex('AC') });
}

export function clearUnitFilterData(runtime: WorkbookRuntime): void {
  const ws = runtime.getSheet('Filter');
  ws.fillRangeValues(8, colLetterToIndex('D'), 8, colLetterToIndex('J'), '');
  ws.fillRangeValues(8, colLetterToIndex('L'), 8, colLetterToIndex('S'), '');
}
