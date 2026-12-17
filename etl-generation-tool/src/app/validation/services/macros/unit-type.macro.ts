import { WorkbookRuntime } from '../workbook-runtime';
import {
  cleanTrim,
  colLetterToIndex,
  findHeaderColumn,
  findHeaderRow,
  getNumericPart,
} from '../../utils/excel-common';
import { MATCH_GREEN, MATCH_RED } from '../../utils/macro-colors';
import { CellValue, WorksheetAdapter } from '../../utils/worksheet-adapter';

const SHEET_UNIT = 'Unit Type';
const SHEET_MAIN = 'Main_Filter';

type UnitTypeAggregate = {
  description: unknown;
  beds: unknown;
  baths: unknown;
  sqftVals: Map<string, true>;
};

/** Align compliance text (e.g. "0 ", "1.000000") with Voyager numeric columns for formula checks. */
function normalizeUnitCount(val: unknown): number {
  const n = getNumericPart(val);
  return n === null ? 0 : Math.trunc(n);
}

function normalizeUnitSqft(val: unknown): number {
  const n = getNumericPart(val);
  return n === null ? 0 : n;
}

/** Keep Voyager report text (e.g. 625.000000, 1.000000) for Results / export display. */
function voyagerReportCell(ws: WorksheetAdapter, row: number, col: number): CellValue {
  const text = cleanTrim(ws.getText(row, col));
  if (text !== '') {
    return text;
  }
  const raw = ws.get(row, col);
  if (raw === null || raw === undefined) {
    return '';
  }
  return raw;
}

function isMissingPropertyCode(prop: unknown): boolean {
  const p = cleanTrim(String(prop ?? '')).toLowerCase();
  return p === '' || p === '0';
}

function propertyCodeFromUnitTypeKey(unitTypeCode: string): string {
  const key = cleanTrim(unitTypeCode);
  const sep = key.indexOf('_');
  if (sep <= 0) {
    return '';
  }
  return key.slice(0, sep);
}

/** Property Control B3 is often blank/0 while Voyager report and unit type keys carry the real code. */
export function resolveSourcePropertyCode(
  wsPropertyControl: WorksheetAdapter | undefined,
  voyagerPropertyCode: string,
  unitTypeCodes: Iterable<string>,
): string {
  let code = cleanTrim(wsPropertyControl?.get(3, 2) ?? '');
  if (!isMissingPropertyCode(code)) {
    return code;
  }
  if (!isMissingPropertyCode(voyagerPropertyCode)) {
    return cleanTrim(voyagerPropertyCode);
  }
  for (const utc of unitTypeCodes) {
    const fromUnit = propertyCodeFromUnitTypeKey(utc);
    if (!isMissingPropertyCode(fromUnit)) {
      return fromUnit;
    }
  }
  return '';
}

function getPropertyNameFromMatrix(
  runtime: WorkbookRuntime,
  propmatrixpath: string,
  propertyCode: string,
): string {
  if (!runtime.fs) {
    return '';
  }
  const folderPath = runtime.pathHelpers.ensureTrailingSlash(propmatrixpath);
  const files = runtime.fs.listExcelFilesInDirectory(folderPath);
  const headerRow = 5;
  for (const filePath of files) {
    const wbMatrix = runtime.fs.openWorkbook(filePath);
    try {
      for (const ws of wbMatrix.worksheets()) {
        let colCode = 0;
        let colName = 0;
        const lastCol = ws.lastColInRow(headerRow);
        for (let i = 1; i <= lastCol; i++) {
          const headerVal = cleanTrim(ws.get(headerRow, i) ?? '').toLowerCase();
          if (headerVal.includes('property code')) {
            colCode = i;
          }
          if (headerVal.includes('property name') || headerVal.includes('description')) {
            colName = i;
          }
        }
        if (colCode > 0 && colName > 0) {
          const lastRow = ws.lastUsedRowInCol(colCode);
          for (let i = headerRow + 1; i <= lastRow; i++) {
            if (
              cleanTrim(ws.get(i, colCode) ?? '').toLowerCase() ===
              cleanTrim(propertyCode).toLowerCase()
            ) {
              return cleanTrim(ws.get(i, colName) ?? '');
            }
          }
        }
      }
    } finally {
      wbMatrix.close();
    }
  }
  return '';
}

function identifySourceColumns(wsSource: WorksheetAdapter, headerRow: number, lastCol: number) {
  let colUnitType = 0;
  let colDescription = 0;
  let colBeds = 0;
  let colBaths = 0;
  let colSQFT = 0;
  let colRent = 0;
  for (let col = 1; col <= lastCol; col++) {
    const headerValue = cleanTrim(String(wsSource.get(headerRow, col) ?? '').replace(/\n/g, ' ')).toLowerCase();
    if (headerValue.includes('voyager unit type') && !headerValue.includes('description')) {
      colUnitType = col;
    }
    if (headerValue.includes('description')) {
      colDescription = col;
    }
    if (headerValue.includes('bedroom size')) {
      colBeds = col;
    }
    if (headerValue.includes('bathroom size')) {
      colBaths = col;
    }
    if (headerValue.includes('square footage')) {
      colSQFT = col;
    }
    if (headerValue.includes('market unit rent')) {
      colRent = col;
    }
  }
  return { colUnitType, colDescription, colBeds, colBaths, colSQFT, colRent };
}

export function refreshUnitTypeValidationFormulas(runtime: WorkbookRuntime): void {
  applyValidationFormulas(runtime, runtime.getSheet(SHEET_UNIT));
}

function applyValidationFormulas(runtime: WorkbookRuntime, wsDest: WorksheetAdapter): void {
  const lastRowJ = wsDest.lastUsedRowInCol(colLetterToIndex('J'));
  const lastRowQ = wsDest.lastUsedRowInCol(colLetterToIndex('Q'));
  let lastValFormulaRow = Math.max(lastRowJ, lastRowQ);
  if (lastValFormulaRow < 7) {
    lastValFormulaRow = 7;
  }

  if (lastRowJ >= 7) {
    wsDest.sortRowsByColumn(7, lastRowJ, colLetterToIndex('J'), 9, 14, true);
  }
  if (lastRowQ >= 7) {
    wsDest.sortRowsByColumn(7, lastRowQ, colLetterToIndex('Q'), 16, 21, true);
  }

  runtime.refreshFormulaEngine();

  runtime.setFormulaFillDown(
    SHEET_UNIT,
    colLetterToIndex('B'),
    7,
    lastValFormulaRow,
    '=IF(J7="","",ISNUMBER(MATCH(J7,$Q:$Q,0)))',
  );
  runtime.setFormulaFillDown(
    SHEET_UNIT,
    colLetterToIndex('A'),
    7,
    lastValFormulaRow,
    '=IF(B7=FALSE,FALSE,I7=INDEX($P:$P,MATCH(J7,$Q:$Q,0)))',
  );
  runtime.setFormulaFillDown(
    SHEET_UNIT,
    colLetterToIndex('C'),
    7,
    lastValFormulaRow,
    '=IF(B7=FALSE,FALSE,K7=INDEX($R:$R,MATCH(J7,$Q:$Q,0)))',
  );
  runtime.setFormulaFillDown(
    SHEET_UNIT,
    colLetterToIndex('D'),
    7,
    lastValFormulaRow,
    '=IF(B7=FALSE,FALSE,ABS(VALUE(L7)-VALUE(INDEX($S:$S,MATCH(J7,$Q:$Q,0))))<0.000001)',
  );
  runtime.setFormulaFillDown(
    SHEET_UNIT,
    colLetterToIndex('E'),
    7,
    lastValFormulaRow,
    '=IF(B7=FALSE,FALSE,ABS(VALUE(M7)-VALUE(INDEX($T:$T,MATCH(J7,$Q:$Q,0))))<0.000001)',
  );
  runtime.setFormulaFillDown(
    SHEET_UNIT,
    colLetterToIndex('F'),
    7,
    lastValFormulaRow,
    '=IF(B7=FALSE,FALSE,ABS(VALUE(N7)-VALUE(INDEX($U:$U,MATCH(J7,$Q:$Q,0))))<0.000001)',
  );

  wsDest.applyBooleanConditionalFormat(
    7,
    colLetterToIndex('A'),
    lastValFormulaRow,
    colLetterToIndex('F'),
    MATCH_GREEN,
    MATCH_RED,
  );

  if (lastRowJ >= 7) {
    wsDest.setCol(2, 'C', wsDest.countNonEmptyInColumn(colLetterToIndex('J'), 7, lastRowJ));
  } else {
    wsDest.setCol(2, 'C', 0);
  }
  if (lastRowQ >= 7) {
    wsDest.setCol(3, 'C', wsDest.countNonEmptyInColumn(colLetterToIndex('Q'), 7, lastRowQ));
  } else {
    wsDest.setCol(3, 'C', 0);
  }
}

export function runUnitTypeValidation(runtime: WorkbookRuntime): void {
  const wsMain = runtime.getSheet(SHEET_MAIN);
  const wsDest = runtime.getSheet(SHEET_UNIT);

  let propmatrixpath = cleanTrim(wsMain.getCol(11, 'D') ?? '');
  let folderPath = cleanTrim(wsMain.getCol(14, 'D') ?? '');
  const voyagerPath = cleanTrim(wsMain.getCol(11, 'L') ?? '');

  if (!runtime.fs) {
    runtime.notify('Upload the Compliance Workbook and Voyager files for Unit Type validation.', 'warning');
    return;
  }

  // The Property Matrix is optional: it only supplies the property name used in a blank unit type description.
  // Without it the property code is used there instead.
  const hasMatrix = propmatrixpath !== '' && runtime.fs.directoryExists(propmatrixpath);
  if (hasMatrix) {
    propmatrixpath = runtime.pathHelpers.ensureTrailingSlash(propmatrixpath);
  }

  if (folderPath === '' || !runtime.fs.directoryExists(folderPath)) {
    runtime.notify('Invalid Compliance Workbook folder path.', 'warning');
    return;
  }
  folderPath = runtime.pathHelpers.ensureTrailingSlash(folderPath);

  if (voyagerPath === '' || !runtime.fs.fileExists(voyagerPath)) {
    runtime.notify('Invalid Voyager report file path.', 'warning');
    return;
  }

  wsDest.clearColRangeContentsAndFormat('I', 'N', 7, Math.max(wsDest.findLastUsedRow(), 7));
  let r = 7;

  const wbVoyager = runtime.fs.openWorkbook(voyagerPath);
  try {
    const sheets = wbVoyager.worksheets();
    if (sheets.length === 0) {
      runtime.notify('Voyager workbook has no sheets.', 'error');
      return;
    }
    const wsVoyager = sheets[0];
    const a2 = String(wsVoyager.get(2, 1) ?? '');
    const voyagerPropertyCode = cleanTrim(a2.replace(/property=/i, ''));
    wsDest.setCol(1, 'C', voyagerPropertyCode);

    const colPropVoy = findHeaderColumn(wsVoyager, 'Property');
    const colUTVoy = findHeaderColumn(wsVoyager, 'Unit Type');
    const colUTDescVoy = findHeaderColumn(wsVoyager, 'Description');
    const colsqftVoy = findHeaderColumn(wsVoyager, 'Sqft');
    const colBedVoy = findHeaderColumn(wsVoyager, 'Rooms');
    const colBathVoy = findHeaderColumn(wsVoyager, 'Baths');

    if (colUTVoy === 0) {
      runtime.notify("'Unit Type' column not found in Voyager Directory.", 'error');
      return;
    }
    const headerRowVoyDir = findHeaderRow(wsVoyager, 'Unit Type');
    if (headerRowVoyDir === 0) {
      runtime.notify('Unit Type column header not found in Voyager Directory.', 'error');
      return;
    }

    const lastVoyRow = wsVoyager.lastUsedRowInCol(colUTVoy);
    let destRow = 7;
    for (let i = headerRowVoyDir + 1; i <= lastVoyRow; i++) {
      if (cleanTrim(wsVoyager.get(i, colUTVoy) ?? '') === '') {
        continue;
      }
      if (colPropVoy > 0) {
        wsDest.setCol(destRow, 'P', wsVoyager.get(i, colPropVoy));
      }
      wsDest.setCol(destRow, 'Q', wsVoyager.get(i, colUTVoy));
      if (colUTDescVoy > 0) {
        wsDest.setCol(destRow, 'R', wsVoyager.get(i, colUTDescVoy));
      }
      if (colsqftVoy > 0) {
        wsDest.setCol(destRow, 'S', voyagerReportCell(wsVoyager, i, colsqftVoy));
      }
      if (colBedVoy > 0) {
        wsDest.setCol(destRow, 'T', voyagerReportCell(wsVoyager, i, colBedVoy));
      }
      if (colBathVoy > 0) {
        wsDest.setCol(destRow, 'U', voyagerReportCell(wsVoyager, i, colBathVoy));
      }
      destRow += 1;
    }
  } finally {
    wbVoyager.close();
  }

  const complianceFiles = runtime.fs.listExcelFilesInDirectory(folderPath);
  if (complianceFiles.length === 0) {
    runtime.notify('No Excel files found.', 'info');
    return;
  }

  let voyagerPropertyCode = cleanTrim(wsDest.getCol(1, 'C') ?? '');

  for (const filePath of complianceFiles) {
    const dict = new Map<string, UnitTypeAggregate>();
    const wbSource = runtime.fs.openWorkbook(filePath);
    try {
      const wsPropertyControl = wbSource.getSheet('Property Control');
      if (!wsPropertyControl) {
        continue;
      }
      const wsSource = wbSource.getSheet('AMI & Unit Type Mapping');
      if (!wsSource) {
        continue;
      }
      const headerRow = 1;
      const lastRow = wsSource.lastUsedRowInCol(1);
      const lastCol = wsSource.lastColInRow(headerRow);
      const cols = identifySourceColumns(wsSource, headerRow, lastCol);
      const matrix = wsSource.toMatrix();

      for (let i = 1; i < matrix.length; i++) {
        const row = matrix[i];
        const unitTypeCode = cleanTrim(String(row[cols.colUnitType - 1] ?? ''));
        if (unitTypeCode === '' || cols.colUnitType === 0) {
          continue;
        }
        const sqftKey = String(normalizeUnitSqft(row[cols.colSQFT - 1]));
        if (!dict.has(unitTypeCode)) {
          const sqftVals = new Map<string, true>();
          sqftVals.set(sqftKey, true);
          dict.set(unitTypeCode, {
            description: row[cols.colDescription - 1],
            beds: normalizeUnitCount(row[cols.colBeds - 1]),
            baths: normalizeUnitCount(row[cols.colBaths - 1]),
            sqftVals,
          });
        } else {
          dict.get(unitTypeCode)!.sqftVals.set(sqftKey, true);
        }
      }

      const propertyCode = resolveSourcePropertyCode(
        wsPropertyControl,
        voyagerPropertyCode,
        dict.keys(),
      );
      const propertyName = hasMatrix ? getPropertyNameFromMatrix(runtime, propmatrixpath, propertyCode) : propertyCode;

      for (const [unitTypeCode, item] of dict) {
        wsDest.setCol(r, 'I', propertyCode);
        wsDest.setCol(r, 'J', unitTypeCode);
        let descText = cleanTrim(String(item.description ?? ''));
        if (descText === '') {
          descText = `${propertyName} ${item.beds} Bed ${item.baths} Bath`;
        }
        wsDest.setCol(r, 'K', descText);
        if (item.sqftVals.size === 1) {
          const sqftKey = [...item.sqftVals.keys()][0];
          wsDest.setCol(r, 'L', normalizeUnitSqft(sqftKey));
        } else {
          wsDest.setCol(r, 'L', 0);
        }
        wsDest.setCol(r, 'M', item.beds as CellValue);
        wsDest.setCol(r, 'N', item.baths as CellValue);
        r += 1;
      }
    } finally {
      wbSource.close();
    }
  }

  applyValidationFormulas(runtime, wsDest);
  runtime.notify('Unit Type Validation populated successfully.', 'info');
}

export function clearUnitTypeFilterData(runtime: WorkbookRuntime): void {
  const ws = runtime.getSheet(SHEET_MAIN);
  ws.setMergedRowValues(11, 'D', 'J', '');
  ws.setMergedRowValues(14, 'D', 'J', '');
  ws.setMergedRowValues(11, 'L', 'R', '');
}

export function clearUnitTypeValidation(runtime: WorkbookRuntime, showMsg = true): void {
  const wsVal = runtime.getSheet(SHEET_UNIT);
  for (let i = 1; i <= 3; i++) {
    wsVal.setMergedRowValues(i, 'C', 'D', '');
  }
  let lastRow = wsVal.lastUsedRowInCol(colLetterToIndex('A'));
  if (lastRow < 7) {
    lastRow = 7;
  }
  for (let col = 1; col <= 21; col++) {
    if (col !== 8 && col !== 15) {
      for (let row = 7; row <= lastRow; row++) {
        wsVal.set(row, col, null);
        wsVal.clearInteriorCell(row, col);
      }
    }
  }
  if (showMsg) {
    runtime.notify('Unit Type Validation sheet cleared successfully.', 'info');
  }
}
