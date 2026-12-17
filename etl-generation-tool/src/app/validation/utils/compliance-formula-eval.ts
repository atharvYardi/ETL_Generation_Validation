import { HyperFormula, type RawCellContent } from 'hyperformula';
import * as XLSX from 'xlsx';
import { toHyperFormulaSyntax } from '../services/workbook-runtime';
import { cleanTrim } from './excel-common';
import { vbaIsDate } from './date-vba';
import type { CellValue } from './worksheet-adapter';

function isFormulaPlaceholder(val: CellValue): boolean {
  if (val === null || val === undefined || val === '') {
    return true;
  }
  if (typeof val === 'number' && val === 0) {
    return true;
  }
  return cleanTrim(String(val)) === '0';
}

function hyperFormulaValueToCell(val: unknown): CellValue {
  if (val === null || val === undefined) {
    return null;
  }
  if (typeof val === 'object' && val !== null && 'type' in val) {
    return null;
  }
  if (typeof val === 'number' || typeof val === 'boolean' || typeof val === 'string') {
    return val;
  }
  return String(val);
}

function xlsxWorkbookToHyperFormulaSheets(wb: XLSX.WorkBook): Record<string, RawCellContent[][]> {
  const sheets: Record<string, RawCellContent[][]> = {};
  for (const name of wb.SheetNames) {
    const ws = wb.Sheets[name];
    const ref = ws['!ref'];
    if (!ref) {
      sheets[name] = [[]];
      continue;
    }
    const range = XLSX.utils.decode_range(ref);
    const matrix: RawCellContent[][] = [];
    for (let r = range.s.r; r <= range.e.r; r++) {
      const row: RawCellContent[] = [];
      for (let c = range.s.c; c <= range.e.c; c++) {
        const addr = XLSX.utils.encode_cell({ r, c });
        const cell = ws[addr] as XLSX.CellObject | undefined;
        if (!cell) {
          row.push('');
          continue;
        }
        if (cell.f) {
          const formula = cell.f.startsWith('=') ? cell.f : `=${cell.f}`;
          row.push(toHyperFormulaSyntax(formula));
        } else if (cell.v instanceof Date) {
          row.push(cell.v);
        } else if (cell.v !== undefined) {
          row.push(cell.v as RawCellContent);
        } else {
          row.push('');
        }
      }
      matrix.push(row);
    }
    sheets[name] = matrix;
  }
  return sheets;
}

/** Evaluate cross-sheet formulas in an uploaded compliance workbook (Excel-style). */
export function createComplianceFormulaEngine(buffer: ArrayBuffer): HyperFormula | null {
  try {
    const wb = XLSX.read(buffer, { type: 'array', cellDates: true });
    const sheets = xlsxWorkbookToHyperFormulaSheets(wb);
    return HyperFormula.buildFromSheets(sheets, { licenseKey: 'gpl-v3' });
  } catch {
    return null;
  }
}

export function getEvaluatedSheetCell(
  hf: HyperFormula,
  sheetName: string,
  row: number,
  col: number,
): CellValue {
  const sheetId = hf.getSheetId(sheetName);
  if (sheetId === undefined) {
    return null;
  }
  const val = hf.getCellValue({ sheet: sheetId, row: row - 1, col: col - 1 });
  return hyperFormulaValueToCell(val);
}

const BUILDING_INFO_SHEET = 'Building Info';

/** Value shown on Building Info (formula results included); never reads other tabs directly. */
export function getBuildingInfoCellValue(
  hf: HyperFormula | null,
  ws: { get(row: number, col: number): CellValue },
  row: number,
  col: number,
): CellValue {
  const raw = ws.get(row, col);
  if (vbaIsDate(raw)) {
    return raw;
  }
  if (!isFormulaPlaceholder(raw)) {
    return raw;
  }
  if (hf) {
    const evaluated = getEvaluatedSheetCell(hf, BUILDING_INFO_SHEET, row, col);
    if (evaluated !== null && evaluated !== '') {
      return evaluated;
    }
  }
  return raw;
}
