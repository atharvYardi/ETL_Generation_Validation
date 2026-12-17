import { WorkbookRuntime } from '../workbook-runtime';
import {
  cleanTrim,
  colLetterToIndex,
  findHeaderColumnInRow,
  findHeaderRowWide,
} from '../../utils/excel-common';
import { formatMmDdYyyy, handleFirstCreditYearValue, vbaIsDate } from '../../utils/date-vba';
import { MATCH_GREEN, MATCH_RED } from '../../utils/macro-colors';
import { getStateAbbreviationBuilding } from '../../utils/state-abbreviation';
import {
  createComplianceFormulaEngine,
  getBuildingInfoCellValue,
} from '../../utils/compliance-formula-eval';
import { WorksheetAdapter } from '../../utils/worksheet-adapter';
import type { ExternalWorkbook } from '../workbook-runtime';

const SHEET_BUILDING = 'Building';
const SHEET_MAIN = 'Main_Filter';

const MATCH_MAP: [string, string, string][] = [
  ['A', 'B', 'C'],
  ['D', 'E', 'F'],
  ['G', 'H', 'I'],
  ['J', 'K', 'L'],
  ['M', 'N', 'O'],
  ['P', 'Q', 'R'],
  ['S', 'T', 'U'],
  ['V', 'W', 'X'],
  ['Y', 'Z', 'AA'],
  ['AB', 'AC', 'AD'],
];

const OVERALL_COLS = ['C', 'F', 'I', 'L', 'O', 'R', 'U', 'X', 'AA', 'AD'];

function isMissingPropertyCode(prop: unknown): boolean {
  const p = cleanTrim(String(prop ?? '')).toLowerCase();
  return p === '' || p === '0';
}

/** Match Voyager report row when compliance property code is blank or 0 (common formula default). */
export function lookupVoyagerSourceRow(
  dict: Map<string, number>,
  tgtPropKey: string,
  tgtBldg: string,
): { srcRow: number; matchedKey: string } | null {
  const directKey = `${tgtPropKey}|${tgtBldg}`;
  if (dict.has(directKey)) {
    return { srcRow: dict.get(directKey)!, matchedKey: directKey };
  }
  if (!isMissingPropertyCode(tgtPropKey)) {
    return null;
  }
  const matches = [...dict.keys()].filter((k) => {
    const parts = k.split('|');
    return parts.length >= 2 && parts[parts.length - 1] === tgtBldg;
  });
  if (matches.length !== 1) {
    return null;
  }
  const matchedKey = matches[0];
  return { srcRow: dict.get(matchedKey)!, matchedKey };
}

export function pullVoyagerFromSecondReport(runtime: WorkbookRuntime): void {
  const wsFilter = runtime.getSheet(SHEET_MAIN);
  const wsTarget = runtime.getSheet(SHEET_BUILDING);
  pullVoyagerFromSecondReportSheets(runtime, wsFilter, wsTarget);
}

function pullVoyagerFromSecondReportSheets(
  runtime: WorkbookRuntime,
  wsFilter: WorksheetAdapter,
  wsTarget: WorksheetAdapter,
): void {
  const filePath = cleanTrim(wsFilter.getCol(8, 'L') ?? '');
  if (filePath === '' || !runtime.fs?.fileExists(filePath)) {
    return;
  }
  const wbSrc = runtime.fs.openWorkbook(filePath);
  try {
    const sheets = wbSrc.worksheets();
    if (sheets.length === 0) {
      return;
    }
    const wsSrc = sheets[0];
    const headerRow = findHeaderRowWide(wsSrc, 'Property');
    if (headerRow === 0) {
      return;
    }

    const propCol = findHeaderColumnInRow(wsSrc, headerRow, 'Property');
    const bldgCol = findHeaderColumnInRow(wsSrc, headerRow, 'Building');
    const addrCol = findHeaderColumnInRow(wsSrc, headerRow, 'Building Address');
    const cityStateZipCol = findHeaderColumnInRow(wsSrc, headerRow, 'City-State-Zip');
    const countyCol = findHeaderColumnInRow(wsSrc, headerRow, 'County');
    const pisdCol = findHeaderColumnInRow(wsSrc, headerRow, 'Placed in Service Date');
    const allocCol = findHeaderColumnInRow(wsSrc, headerRow, 'Date of Allocation');
    const binAcqCol = findHeaderColumnInRow(wsSrc, headerRow, 'BIN Acquisition');
    const binRehabCol = findHeaderColumnInRow(wsSrc, headerRow, 'BIN Rehabilitation');
    const firstCreditCol = findHeaderColumnInRow(wsSrc, headerRow, 'First Credit Year');
    if (propCol === 0 || bldgCol === 0) {
      return;
    }

    const dict = new Map<string, number>();
    const lastRow = wsSrc.lastUsedRowInCol(bldgCol);
    let currentProp = '';
    for (let r = headerRow + 1; r <= lastRow; r++) {
      if (cleanTrim(wsSrc.get(r, propCol) ?? '') !== '') {
        currentProp = cleanTrim(wsSrc.get(r, propCol) ?? '');
      }
      if (currentProp === '') {
        continue;
      }
      const srcBldg = cleanTrim(String(wsSrc.get(r, bldgCol) ?? ''));
      if (srcBldg === '') {
        continue;
      }
      for (const p of currentProp.split(',')) {
        const key = `${cleanTrim(p).toLowerCase()}|${srcBldg}`;
        dict.set(key, r);
      }
    }

    let tgtPropKey = '';
    let tgtPropDisplay = '';
    const tgtLastRow = wsTarget.lastUsedRowInCol(colLetterToIndex('D'));
    for (let tr = 7; tr <= tgtLastRow; tr++) {
      if (cleanTrim(wsTarget.getCol(tr, 'A') ?? '') !== '') {
        tgtPropDisplay = cleanTrim(wsTarget.getCol(tr, 'A') ?? '');
        tgtPropKey = tgtPropDisplay.toLowerCase();
      }
      if (tgtPropKey === '') {
        continue;
      }
      const tgtBldg = cleanTrim(String(wsTarget.getCol(tr, 'D') ?? ''));
      if (tgtBldg === '') {
        continue;
      }
      const match = lookupVoyagerSourceRow(dict, tgtPropKey, tgtBldg);
      if (!match) {
        continue;
      }
      const { srcRow } = match;
      let voyProp = cleanTrim(String(wsSrc.get(srcRow, propCol) ?? ''));
      if (voyProp === '') {
        for (let pr = srcRow; pr >= headerRow + 1; pr--) {
          const p = cleanTrim(String(wsSrc.get(pr, propCol) ?? ''));
          if (p !== '') {
            voyProp = p;
            break;
          }
        }
      }
      wsTarget.setCol(tr, 'B', voyProp);
      wsTarget.setCol(tr, 'E', cleanTrim(String(wsSrc.get(srcRow, bldgCol) ?? '')));
      if (addrCol > 0) {
        wsTarget.setCol(tr, 'H', wsSrc.get(srcRow, addrCol));
      }
      if (cityStateZipCol > 0) {
        wsTarget.setCol(tr, 'K', wsSrc.get(srcRow, cityStateZipCol));
      }
      if (countyCol > 0) {
        wsTarget.setCol(tr, 'N', wsSrc.get(srcRow, countyCol));
      }
      if (pisdCol > 0 && vbaIsDate(wsSrc.get(srcRow, pisdCol))) {
        wsTarget.setCol(tr, 'Q', formatMmDdYyyy(wsSrc.get(srcRow, pisdCol)));
      }
      if (allocCol > 0 && vbaIsDate(wsSrc.get(srcRow, allocCol))) {
        wsTarget.setCol(tr, 'T', formatMmDdYyyy(wsSrc.get(srcRow, allocCol)));
      }
      if (binAcqCol > 0) {
        wsTarget.setCol(tr, 'W', wsSrc.get(srcRow, binAcqCol));
      }
      if (binRehabCol > 0) {
        wsTarget.setCol(tr, 'Z', wsSrc.get(srcRow, binRehabCol));
      }
      if (firstCreditCol > 0) {
        wsTarget.setCol(tr, 'AC', handleFirstCreditYearValue(wsSrc.getText(srcRow, firstCreditCol)));
      }
    }
  } finally {
    wbSrc.close();
  }
}

const BUILDING_DATE_COLS = new Set(['P', 'Q', 'S', 'T']);

function buildingValuesMatch(srcCol: string, srcVal: string, voyVal: string): boolean {
  if (srcVal === '' && voyVal === '') {
    return true;
  }
  if (BUILDING_DATE_COLS.has(srcCol)) {
    const left = vbaIsDate(srcVal) ? formatMmDdYyyy(srcVal) : srcVal;
    const right = vbaIsDate(voyVal) ? formatMmDdYyyy(voyVal) : voyVal;
    return cleanTrim(left) === cleanTrim(right);
  }
  if (srcCol === 'AB') {
    return (
      handleFirstCreditYearValue(srcVal) === handleFirstCreditYearValue(voyVal) &&
      handleFirstCreditYearValue(srcVal) !== ''
    );
  }
  if (srcCol === 'A') {
    return cleanTrim(srcVal).toLowerCase() === cleanTrim(voyVal).toLowerCase();
  }
  return srcVal === voyVal;
}

export function matchSourceVsVoyagerBuilding(runtime: WorkbookRuntime): void {
  const ws = runtime.getSheet(SHEET_BUILDING);
  const lastRow = ws.lastUsedRowInCol(colLetterToIndex('A'));
  for (let r = 7; r <= lastRow; r++) {
    for (const [srcCol, voyCol, matchCol] of MATCH_MAP) {
      const srcVal = cleanTrim(String(ws.getCol(r, srcCol) ?? ''));
      const voyVal = cleanTrim(String(ws.getCol(r, voyCol) ?? ''));
      const match = buildingValuesMatch(srcCol, srcVal, voyVal);
      ws.setCol(r, matchCol, match);
      ws.setInterior(r, colLetterToIndex(matchCol), match ? MATCH_GREEN : MATCH_RED);
    }
  }
}

export function overallRowMatchStatus(runtime: WorkbookRuntime): void {
  const ws = runtime.getSheet(SHEET_BUILDING);
  const lastRow = ws.lastUsedRowInCol(colLetterToIndex('A'));
  for (let r = 7; r <= lastRow; r++) {
    let allTrue = true;
    for (const col of OVERALL_COLS) {
      if (ws.getCol(r, col) !== true) {
        allTrue = false;
        break;
      }
    }
    ws.setCol(r, 'AE', allTrue ? 'YES' : 'NO');
    ws.setInterior(r, colLetterToIndex('AE'), allTrue ? MATCH_GREEN : MATCH_RED);
  }
}

export function populateDistinctPropertyCodes(runtime: WorkbookRuntime): void {
  const ws = runtime.getSheet(SHEET_BUILDING);
  const dict = new Set<string>();
  let srcBldgCount = 0;
  let voyBldgCount = 0;
  const lastRow = ws.lastUsedRowInCol(colLetterToIndex('A'));
  for (let r = 7; r <= lastRow; r++) {
    const prop = cleanTrim(String(ws.getCol(r, 'A') ?? ''));
    if (prop !== '') {
      dict.add(prop);
    }
    if (cleanTrim(String(ws.getCol(r, 'D') ?? '')) !== '') {
      srcBldgCount += 1;
    }
    if (cleanTrim(String(ws.getCol(r, 'E') ?? '')) !== '') {
      voyBldgCount += 1;
    }
  }
  ws.setCol(1, 'C', dict.size > 0 ? [...dict].join(', ') : '');
  ws.setCol(2, 'C', srcBldgCount);
  ws.setCol(3, 'C', voyBldgCount);
}

export function pullBuildingDataFromFolder(runtime: WorkbookRuntime): void {
  try {
    const wsFilter = runtime.getSheet(SHEET_MAIN);
    const wsTarget = runtime.getSheet(SHEET_BUILDING);
    wsTarget.clearColRangeContentsAndFormat('A', 'AB', 7, Math.max(wsTarget.findLastUsedRow(), 7));

    if (!runtime.fs) {
      runtime.notify('Upload the Compliance Workbook folder files for this property.', 'warning');
      return;
    }

    let folderPath = cleanTrim(wsFilter.getCol(8, 'D') ?? '');
    if (folderPath === '' || !runtime.fs.directoryExists(folderPath)) {
      runtime.notify('Invalid folder path in D8:J8', 'warning');
      return;
    }
    folderPath = runtime.pathHelpers.ensureTrailingSlash(folderPath);

    let destRow = 7;
    const files = runtime.fs.listExcelFilesInDirectory(folderPath);
    for (const filePath of files) {
      const wbSrc = runtime.fs.openWorkbook(filePath);
      try {
        const wsSrc = wbSrc.getSheet('Building Info');
        if (!wsSrc) {
          continue;
        }
        const formulaEngine = complianceFormulaEngine(wbSrc);
        const headerRow = findHeaderRowWide(wsSrc, 'Voyager Property ID');
        if (headerRow === 0) {
          continue;
        }
        const srcCol = findHeaderColumnInRow(wsSrc, headerRow, 'Voyager Property ID');
        const bldgCol = findHeaderColumnInRow(wsSrc, headerRow, 'Voyager Building ID');
        const addrCol = findHeaderColumnInRow(wsSrc, headerRow, 'Building Address');
        const cityCol = findHeaderColumnInRow(wsSrc, headerRow, 'Building City');
        const stateCol = findHeaderColumnInRow(wsSrc, headerRow, 'Building State');
        const zipCol = findHeaderColumnInRow(wsSrc, headerRow, 'Building ZIP');
        const countyCol = findHeaderColumnInRow(wsSrc, headerRow, 'Building County');
        const pisdCol = findHeaderColumnInRow(wsSrc, headerRow, 'Placed In Service Date');
        const allocCol = findHeaderColumnInRow(wsSrc, headerRow, 'Date of Allocation');
        const acqRehabCol = findHeaderColumnInRow(wsSrc, headerRow, 'Acquisition or Rehab');
        const binCol = findHeaderColumnInRow(wsSrc, headerRow, 'BIN #');
        const firstCreditCol = findHeaderColumnInRow(wsSrc, headerRow, 'First Credit Year');
        if (srcCol === 0 || bldgCol === 0) {
          continue;
        }
        if (!wsSrc.columnHasAnyValue(bldgCol)) {
          continue;
        }
        const lastRow = wsSrc.lastUsedRowInCol(bldgCol);
        for (let r = headerRow + 1; r <= lastRow; r++) {
          const bldgId = cleanTrim(
            String(getBuildingInfoCellValue(formulaEngine, wsSrc, r, bldgCol) ?? ''),
          );
          if (bldgId === '') {
            continue;
          }
          const propId = getBuildingInfoCellValue(formulaEngine, wsSrc, r, srcCol);
          wsTarget.setCol(destRow, 'A', propId);
          wsTarget.setCol(destRow, 'D', getBuildingInfoCellValue(formulaEngine, wsSrc, r, bldgCol));
          if (addrCol > 0) {
            wsTarget.setCol(destRow, 'G', getBuildingInfoCellValue(formulaEngine, wsSrc, r, addrCol));
          }
          if (countyCol > 0) {
            wsTarget.setCol(destRow, 'M', getBuildingInfoCellValue(formulaEngine, wsSrc, r, countyCol));
          }
          if (cityCol > 0 && stateCol > 0 && zipCol > 0) {
            const cityStateZip = `${cleanTrim(String(getBuildingInfoCellValue(formulaEngine, wsSrc, r, cityCol) ?? ''))}, ${getStateAbbreviationBuilding(getBuildingInfoCellValue(formulaEngine, wsSrc, r, stateCol))} ${cleanTrim(String(getBuildingInfoCellValue(formulaEngine, wsSrc, r, zipCol) ?? ''))}`;
            wsTarget.setCol(destRow, 'J', cityStateZip);
          }
          if (pisdCol > 0 && vbaIsDate(getBuildingInfoCellValue(formulaEngine, wsSrc, r, pisdCol))) {
            wsTarget.setCol(
              destRow,
              'P',
              formatMmDdYyyy(getBuildingInfoCellValue(formulaEngine, wsSrc, r, pisdCol)),
            );
          }
          if (allocCol > 0 && vbaIsDate(getBuildingInfoCellValue(formulaEngine, wsSrc, r, allocCol))) {
            wsTarget.setCol(
              destRow,
              'S',
              formatMmDdYyyy(getBuildingInfoCellValue(formulaEngine, wsSrc, r, allocCol)),
            );
          }
          if (acqRehabCol > 0 && binCol > 0) {
            const acqRehab = cleanTrim(
              String(getBuildingInfoCellValue(formulaEngine, wsSrc, r, acqRehabCol) ?? ''),
            ).toLowerCase();
            const binVal = getBuildingInfoCellValue(formulaEngine, wsSrc, r, binCol);
            if (acqRehab === 'rehab') {
              wsTarget.setCol(destRow, 'Y', binVal);
            } else if (acqRehab === 'acquisition') {
              wsTarget.setCol(destRow, 'V', binVal);
            }
          }
          if (firstCreditCol > 0) {
            wsTarget.setCol(
              destRow,
              'AB',
              handleFirstCreditYearValue(
                getBuildingInfoCellValue(formulaEngine, wsSrc, r, firstCreditCol),
              ),
            );
          }
          destRow += 1;
        }
      } finally {
        wbSrc.close();
      }
    }

    pullVoyagerFromSecondReportSheets(runtime, wsFilter, wsTarget);
    matchSourceVsVoyagerBuilding(runtime);
    overallRowMatchStatus(runtime);
    populateDistinctPropertyCodes(runtime);
    runtime.notify('Building Data validation completed successfully.', 'info');
  } catch (err) {
    runtime.notify(`Error: ${err instanceof Error ? err.message : String(err)}`, 'error');
  }
}

export function clearBuildingAllData(runtime: WorkbookRuntime, showMsg = true): void {
  const ws = runtime.getSheet(SHEET_BUILDING);
  for (let i = 1; i <= 3; i++) {
    ws.setMergedRowValues(i, 'C', 'E', '');
  }
  let lastRow = ws.lastUsedRowInCol(colLetterToIndex('A'));
  if (lastRow < 7) {
    lastRow = 7;
  }
  ws.clearColRangeContentsAndFormat('A', 'AE', 7, lastRow);
  if (showMsg) {
    runtime.notify('Building sheet cleared successfully.', 'info');
  }
}

export function clearBuildingFilterData(runtime: WorkbookRuntime): void {
  const ws = runtime.getSheet(SHEET_MAIN);
  ws.setMergedRowValues(8, 'D', 'J', '');
  ws.setMergedRowValues(8, 'L', 'R', '');
}

function complianceFormulaEngine(wbSrc: ExternalWorkbook): ReturnType<typeof createComplianceFormulaEngine> {
  if (!wbSrc.original) {
    return null;
  }
  return createComplianceFormulaEngine(wbSrc.original);
}
