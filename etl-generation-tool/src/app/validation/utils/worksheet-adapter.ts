import {
  cleanTrim,
  colIndexToLetter,
  colLetterToIndex,
  strCompare,
} from './excel-common';

export type CellValue = string | number | boolean | Date | null;

/** Layout details kept from an uploaded workbook so exports look like the original sheet. */
export interface SheetMeta {
  /** Column widths in characters, index 0 = column A. */
  colWidths?: (number | undefined)[];
  merges?: { r1: number; c1: number; r2: number; c2: number }[];
  /** Row heights in points keyed by 1-based row. */
  rowHeights?: Record<number, number>;
  /** 0-based offset of the first loaded row/column inside the uploaded sheet (when it doesn't start at A1). */
  origin?: { r0: number; c0: number };
  /** Number formats of formatted cells (anything but "General"), keyed "row,col" (1-based). */
  numFmts?: Record<string, string>;
}

export class WorksheetAdapter {
  private data: CellValue[][] = [];
  private interiorColors = new Map<string, string>();
  /** Formula text (without "=") for cells written via runtime.setFormula, keyed "row,col". */
  private formulas = new Map<string, string>();
  meta: SheetMeta = {};

  constructor(
    public readonly name: string,
    initial?: CellValue[][],
  ) {
    if (initial) {
      this.data = initial.map((row) => [...row]);
    }
  }

  private cellKey(row: number, col: number): string {
    return `${row},${col}`;
  }

  get rowsCount(): number {
    return this.data.length;
  }

  ensureSize(minRow: number, minCol: number): void {
    while (this.data.length < minRow) {
      this.data.push([]);
    }
    for (let r = 0; r < minRow; r++) {
      while (this.data[r].length < minCol) {
        this.data[r].push(null);
      }
    }
  }

  /** 1-based row/col, VBA compatible */
  get(row: number, col: number): CellValue {
    const r = row - 1;
    const c = col - 1;
    if (r < 0 || c < 0 || r >= this.data.length) {
      return null;
    }
    const rowArr = this.data[r];
    if (c >= rowArr.length) {
      return null;
    }
    return rowArr[c] ?? null;
  }

  set(row: number, col: number, value: CellValue): void {
    this.ensureSize(row, col);
    this.data[row - 1][col - 1] = value;
    if (this.formulas.size > 0) {
      this.formulas.delete(this.cellKey(row, col));
    }
  }

  /** Remember the formula behind a computed value (used by the Excel export). */
  setFormulaText(row: number, col: number, formula: string): void {
    this.formulas.set(this.cellKey(row, col), formula.replace(/^=/, ''));
  }

  getFormulaText(row: number, col: number): string | null {
    return this.formulas.get(this.cellKey(row, col)) ?? null;
  }

  getCol(row: number, colLetter: string): CellValue {
    return this.get(row, colLetterToIndex(colLetter));
  }

  setCol(row: number, colLetter: string, value: CellValue): void {
    this.set(row, colLetterToIndex(colLetter), value);
  }

  /** VBA Range.Text approximation */
  getText(row: number, col: number): string {
    const v = this.get(row, col);
    if (v === null || v === undefined) {
      return '';
    }
    if (v instanceof Date) {
      return v.toLocaleDateString('en-US');
    }
    return String(v);
  }

  maxUsedColumn(): number {
    let max = 0;
    for (let r = 0; r < this.data.length; r++) {
      max = Math.max(max, this.data[r].length);
    }
    for (let r = 1; r <= this.rowsCount; r++) {
      max = Math.max(max, this.lastColInRow(r));
    }
    return Math.max(max, 1);
  }

  setInterior(row: number, col: number, color: string | null): void {
    const key = this.cellKey(row, col);
    if (color === null) {
      this.interiorColors.delete(key);
    } else {
      this.interiorColors.set(key, color);
    }
  }

  setInteriorColor(row: number, col: number, color: string): void {
    this.setInterior(row, col, color);
  }

  clearInteriorCell(row: number, col: number): void {
    this.setInterior(row, col, null);
  }

  clearInterior(range: { r1: number; c1: number; r2: number; c2: number }): void {
    this.clearInteriorRange(range.r1, range.c1, range.r2, range.c2);
  }

  deleteRow(row: number): void {
    if (row < 1 || row > this.data.length) {
      return;
    }
    this.data.splice(row - 1, 1);
    const next = new Map<string, string>();
    for (const [key, color] of this.interiorColors) {
      const [rs, cs] = key.split(',');
      const r = Number(rs);
      const c = Number(cs);
      if (r < row) {
        next.set(key, color);
      } else if (r > row) {
        next.set(`${r - 1},${c}`, color);
      }
    }
    this.interiorColors = next;
  }

  getInterior(row: number, col: number): string | null {
    return this.interiorColors.get(this.cellKey(row, col)) ?? null;
  }

  clearInteriorRange(r1: number, c1: number, r2: number, c2: number): void {
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        this.clearInteriorCell(r, c);
      }
    }
  }

  clearRangeContentsAndFormat(r1: number, c1: number, r2: number, c2: number): void {
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        this.set(r, c, null);
        this.clearInteriorCell(r, c);
      }
    }
  }

  clearColRangeContentsAndFormat(
    colLetterStart: string,
    colLetterEnd: string,
    rowStart: number,
    rowEnd: number,
  ): void {
    const c1 = colLetterToIndex(colLetterStart);
    const c2 = colLetterToIndex(colLetterEnd);
    this.clearRangeContentsAndFormat(rowStart, c1, rowEnd, c2);
  }

  setMergedRowValues(
    row: number,
    colStartLetter: string,
    colEndLetter: string,
    value: CellValue,
  ): void {
    const c1 = colLetterToIndex(colStartLetter);
    const c2 = colLetterToIndex(colEndLetter);
    for (let c = c1; c <= c2; c++) {
      this.set(row, c, value);
    }
  }

  clearContents(range?: { r1: number; c1: number; r2: number; c2: number }): void {
    if (!range) {
      this.data = [];
      this.interiorColors.clear();
      this.formulas.clear();
      return;
    }
    for (let r = range.r1; r <= range.r2; r++) {
      for (let c = range.c1; c <= range.c2; c++) {
        this.set(r, c, null);
      }
    }
  }

  usedRangeBounds(): { r1: number; c1: number; r2: number; c2: number } | null {
    let r1 = Number.POSITIVE_INFINITY;
    let c1 = Number.POSITIVE_INFINITY;
    let r2 = 0;
    let c2 = 0;
    let found = false;
    for (let r = 0; r < this.data.length; r++) {
      const rowArr = this.data[r];
      for (let c = 0; c < rowArr.length; c++) {
        const v = rowArr[c];
        if (v !== null && v !== undefined && cleanTrim(v) !== '') {
          found = true;
          r1 = Math.min(r1, r + 1);
          c1 = Math.min(c1, c + 1);
          r2 = Math.max(r2, r + 1);
          c2 = Math.max(c2, c + 1);
        }
      }
    }
    return found ? { r1, c1, r2, c2 } : null;
  }

  findWhole(what: string): { row: number; col: number } | null {
    const bounds = this.usedRangeBounds();
    if (!bounds) {
      return null;
    }
    for (let r = bounds.r1; r <= bounds.r2; r++) {
      for (let c = bounds.c1; c <= bounds.c2; c++) {
        const cellText = cleanTrim(this.get(r, c));
        if (cellText !== '' && strCompare(cellText, what)) {
          return { row: r, col: c };
        }
      }
    }
    return null;
  }

  findLastUsedRow(): number {
    for (let r = this.data.length - 1; r >= 0; r--) {
      const rowArr = this.data[r];
      for (let c = 0; c < rowArr.length; c++) {
        const v = rowArr[c];
        if (v !== null && v !== undefined && cleanTrim(v) !== '') {
          return r + 1;
        }
      }
    }
    return 0;
  }

  sortRowsByColumn(
    rowStart: number,
    rowEnd: number,
    keyCol: number,
    colsStart: number,
    colsEnd: number,
    ascending = true,
  ): void {
    if (rowEnd <= rowStart) {
      return;
    }
    const rows: { key: string; slice: CellValue[]; fills: (string | null)[] }[] = [];
    for (let r = rowStart; r <= rowEnd; r++) {
      const slice: CellValue[] = [];
      const fills: (string | null)[] = [];
      for (let c = colsStart; c <= colsEnd; c++) {
        slice.push(this.get(r, c));
        fills.push(this.getInterior(r, c));
      }
      rows.push({ key: cleanTrim(this.get(r, keyCol) ?? ''), slice, fills });
    }
    rows.sort((a, b) => {
      const cmp = a.key.localeCompare(b.key, undefined, { sensitivity: 'base' });
      return ascending ? cmp : -cmp;
    });
    for (let i = 0; i < rows.length; i++) {
      const r = rowStart + i;
      const entry = rows[i];
      for (let c = colsStart; c <= colsEnd; c++) {
        const idx = c - colsStart;
        this.set(r, c, entry.slice[idx]);
        const fill = entry.fills[idx];
        if (fill) {
          this.setInterior(r, c, fill);
        } else {
          this.clearInteriorCell(r, c);
        }
      }
    }
  }

  applyBooleanConditionalFormat(
    r1: number,
    c1: number,
    r2: number,
    c2: number,
    trueColor: string,
    falseColor: string,
  ): void {
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        const v = this.get(r, c);
        if (v === true || v === 'TRUE' || v === 'True') {
          this.setInterior(r, c, trueColor);
        } else if (v === false || v === 'FALSE' || v === 'False') {
          this.setInterior(r, c, falseColor);
        }
      }
    }
  }

  columnHasAnyValue(col: number): boolean {
    for (let r = 1; r <= this.rowsCount; r++) {
      if (cleanTrim(this.get(r, col) ?? '') !== '') {
        return true;
      }
    }
    return false;
  }

  describeCol(col: number): string {
    return colIndexToLetter(col);
  }

  fillRangeValues(r1: number, c1: number, r2: number, c2: number, value: CellValue): void {
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        this.set(r, c, value);
      }
    }
  }

  lastColInRow(row: number): number {
    const r = row - 1;
    if (r < 0 || r >= this.data.length) {
      return 0;
    }
    for (let c = this.data[r].length - 1; c >= 0; c--) {
      const v = this.data[r][c];
      if (v !== null && v !== undefined && cleanTrim(v) !== '') {
        return c + 1;
      }
    }
    return 0;
  }

  lastUsedRowInCol(col: number): number {
    for (let r = this.data.length - 1; r >= 0; r--) {
      const v = this.get(r + 1, col);
      if (v !== null && v !== undefined && cleanTrim(v) !== '') {
        return r + 1;
      }
    }
    return 0;
  }

  countNonEmptyFromRow(startRow: number, col = 1): number {
    let count = 0;
    for (let r = startRow; r <= this.rowsCount; r++) {
      const v = this.get(r, col);
      if (v !== null && v !== undefined && cleanTrim(v) !== '') {
        count++;
      }
    }
    return count;
  }

  countNonEmptyInColumn(col: number, startRow: number, endRow?: number): number {
    const last = endRow ?? this.lastUsedRowInCol(col);
    let count = 0;
    for (let r = startRow; r <= last; r++) {
      const v = this.get(r, col);
      if (v !== null && v !== undefined && cleanTrim(v) !== '') {
        count++;
      }
    }
    return count;
  }

  countAFromRow(startRow: number): number {
    let count = 0;
    for (let r = startRow; r <= this.rowsCount; r++) {
      const lastCol = this.lastColInRow(r);
      for (let c = 1; c <= lastCol; c++) {
        const v = this.get(r, c);
        if (v !== null && v !== undefined && cleanTrim(v) !== '') {
          count++;
        }
      }
    }
    return count;
  }

  clone(name?: string): WorksheetAdapter {
    const copy = new WorksheetAdapter(name ?? this.name, this.data.map((row) => [...row]));
    copy.interiorColors = new Map(this.interiorColors);
    copy.formulas = new Map(this.formulas);
    copy.meta = this.meta;
    return copy;
  }

  toMatrix(): CellValue[][] {
    return this.data.map((row) => [...row]);
  }

  static fromMatrix(name: string, matrix: CellValue[][]): WorksheetAdapter {
    return new WorksheetAdapter(name, matrix);
  }
}
