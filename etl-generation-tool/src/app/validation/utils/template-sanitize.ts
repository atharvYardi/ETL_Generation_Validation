import type { CellValue } from './worksheet-adapter';

/** Result sheets: keep title rows 1-6 (labels / headers), drop everything below. */
const RESULT_SHEETS = [
  'Property',
  'Building',
  'Unit Type',
  'Unit',
  'Resident',
  'Roommate',
  'Lease Charges',
  'Security Deposit',
  'Charge & Prepay',
];

/** 1-based rows holding path inputs (columns D..R) on the filter sheets. */
const PATH_ROWS: Record<string, number[]> = {
  Main_Filter: [5, 8, 11, 14],
  Filter: [8, 11, 14, 17, 20, 23, 26, 29],
};

const COL_D = 3;
const COL_R = 17;
const COL_AA = 26;

/**
 * The shipped template was exported from a used workbook. Start like a fresh Excel tool:
 * no sample rows, no stale paths, no pre-selected validations. Mutates the matrix.
 */
export function sanitizeTemplateSheet(name: string, matrix: CellValue[][]): void {
  if (RESULT_SHEETS.includes(name)) {
    matrix.length = Math.min(matrix.length, 6);
    for (let r = 0; r < matrix.length; r++) {
      const row = matrix[r];
      for (let c = 0; c < row.length; c++) {
        const v = row[c];
        const isCountValue = r < 3 && c >= 2;
        const isPivotJunk = typeof v === 'string' && v.startsWith('<openpyxl');
        const isStaleTotal = r === 5 && typeof v === 'string' && v === 'Grand Total';
        if (isCountValue || isPivotJunk || isStaleTotal) {
          row[c] = null;
        }
      }
    }
    return;
  }
  const pathRows = PATH_ROWS[name];
  if (!pathRows) {
    return;
  }
  for (const row1 of pathRows) {
    const row = matrix[row1 - 1];
    if (!row) {
      continue;
    }
    for (let c = COL_D; c <= COL_R && c < row.length; c++) {
      row[c] = null;
    }
  }
  for (const row of matrix) {
    if (row.length > COL_AA && row[COL_AA] !== null && row[COL_AA] !== undefined) {
      row[COL_AA] = false;
    }
  }
}
