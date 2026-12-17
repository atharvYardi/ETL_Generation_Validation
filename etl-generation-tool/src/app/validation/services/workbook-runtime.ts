import { HyperFormula, type ExportedChange, type RawCellContent } from 'hyperformula';
import * as XLSX from 'xlsx';
import type { ValidationSeverity } from '../models/validation.models';
import type { ValidationPlatformId } from '../models/validation-platform.models';
import { cleanTrim } from '../utils/excel-common';
import { CellValue, WorksheetAdapter } from '../utils/worksheet-adapter';

export type RuntimeNotifySeverity = ValidationSeverity;
export type MsgBoxKind = 'info' | 'exclamation' | 'critical';
export type UserMessageFn = (message: string, kind: MsgBoxKind) => void;

export interface ExternalWorkbook {
  readonly filePath: string;
  getSheet(name: string): WorksheetAdapter | undefined;
  worksheets(): WorksheetAdapter[];
  /** The uploaded file exactly as received (used to export exact copies of source sheets). */
  readonly original?: ArrayBuffer;
  close(): void;
}

export interface FileSystemBridge {
  fileExists(filePath: string): boolean;
  directoryExists(dirPath: string): boolean;
  listExcelFilesInDirectory(dirPath: string): string[];
  openWorkbook(filePath: string): ExternalWorkbook;
}

export interface WorkbookRuntimeOptions {
  notify?: (message: string, severity: RuntimeNotifySeverity) => void;
  fs?: FileSystemBridge;
  userMessage?: UserMessageFn;
  resolveUpload?: (pathOrKey: string) => File | undefined;
  platformId?: ValidationPlatformId;
}

function normalizeSlashes(path: string): string {
  return path.replace(/\\/g, '/');
}

function ensureTrailingSlash(path: string): string {
  const p = path.trim();
  if (!p) {
    return p;
  }
  return p.endsWith('/') || p.endsWith('\\') ? p : `${p}/`;
}

/**
 * Excel accepts bare TRUE/FALSE in formulas; HyperFormula needs TRUE() / FALSE()
 * (otherwise #NAME?). Text inside "quotes" is left untouched.
 */
export function toHyperFormulaSyntax(formula: string): string {
  return formula
    .split(/("(?:[^"]|"")*")/)
    .map((part, i) =>
      i % 2 === 1 ? part : part.replace(/\b(TRUE|FALSE)\b(?!\s*\()/gi, (_m, w: string) => `${w.toUpperCase()}()`),
    )
    .join('');
}

function matrixToRaw(matrix: CellValue[][]): RawCellContent[][] {
  return matrix.map((row) =>
    row.map((cell) => {
      if (cell === null || cell === undefined) {
        return '';
      }
      if (cell instanceof Date) {
        return cell;
      }
      return cell as RawCellContent;
    }),
  );
}

function hfValueToCell(val: unknown): CellValue {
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

function xlsxSheetToMatrix(sheet: XLSX.WorkSheet): CellValue[][] {
  const ref = sheet['!ref'];
  if (!ref) {
    return [];
  }
  const range = XLSX.utils.decode_range(ref);
  const matrix: CellValue[][] = [];
  for (let r = 0; r <= range.e.r; r++) {
    const row: CellValue[] = [];
    for (let c = 0; c <= range.e.c; c++) {
      const addr = XLSX.utils.encode_cell({ r, c });
      const cell = sheet[addr] as XLSX.CellObject | undefined;
      if (!cell || cell.v === undefined) {
        row.push(null);
      } else {
        row.push(cell.v as CellValue);
      }
    }
    matrix.push(row);
  }
  return matrix;
}

/** Keep fills, column widths, merges and row heights of an uploaded sheet (for look-alike exports). */
function captureSheetLook(ws: XLSX.WorkSheet, adapter: WorksheetAdapter, matrix: CellValue[][]): void {
  const ref = ws['!ref'];
  if (!ref) {
    return;
  }
  const range = XLSX.utils.decode_range(ref);
  const r0 = range.s.r;
  const c0 = range.s.c;
  const rows = matrix.length;
  let cols = 0;
  for (const row of matrix) {
    cols = Math.max(cols, row.length);
  }
  const numFmts: Record<string, string> = {};
  for (let r = 0; r < rows; r++) {
    for (let c = 0; c < cols; c++) {
      const cell = ws[XLSX.utils.encode_cell({ r: r0 + r, c: c0 + c })] as
        | { z?: unknown; t?: string; s?: { patternType?: string; fgColor?: { rgb?: string } } }
        | undefined;
      const rgb = cell?.s?.patternType === 'solid' ? cell.s.fgColor?.rgb : undefined;
      if (rgb && /^[0-9A-Fa-f]{6}$/.test(rgb)) {
        adapter.setInterior(r + 1, c + 1, `#${rgb.toUpperCase()}`);
      }
      // Number formats (e.g. "#,##0.00_);(#,##0.00)") so exports keep amounts and negatives as in the report.
      if (cell?.t === 'n' && typeof cell.z === 'string' && cell.z !== '' && cell.z !== 'General') {
        numFmts[`${r + 1},${c + 1}`] = cell.z;
      }
    }
  }
  const colWidths: (number | undefined)[] = [];
  (ws['!cols'] ?? []).forEach((col, i) => {
    const idx = i - c0;
    if (idx >= 0 && col && (col.wch || col.wpx)) {
      colWidths[idx] = col.wch ?? Math.round((col.wpx ?? 0) / 7);
    }
  });
  const rowHeights: Record<number, number> = {};
  (ws['!rows'] ?? []).forEach((row, i) => {
    const idx = i - r0;
    if (idx >= 0 && row?.hpt) {
      rowHeights[idx + 1] = row.hpt;
    }
  });
  adapter.meta = {
    origin: { r0, c0 },
    numFmts,
    colWidths,
    rowHeights,
    merges: (ws['!merges'] ?? [])
      .map((m) => ({ r1: m.s.r - r0 + 1, c1: m.s.c - c0 + 1, r2: m.e.r - r0 + 1, c2: m.e.c - c0 + 1 }))
      .filter((m) => m.r1 >= 1 && m.c1 >= 1),
  };
}

export class WorkbookRuntime {
  private sheets = new Map<string, WorksheetAdapter>();
  private hf: HyperFormula | null = null;
  private readonly uploadFiles = new Map<string, File>();
  private readonly notifyFn: (message: string, severity: RuntimeNotifySeverity) => void;
  fs?: FileSystemBridge;
  readonly userMessage: UserMessageFn;
  readonly platformId: ValidationPlatformId;

  constructor(options: WorkbookRuntimeOptions = {}) {
    this.notifyFn = options.notify ?? (() => undefined);
    this.fs = options.fs;
    this.platformId = options.platformId ?? 'realpage';
    this.userMessage =
      options.userMessage ??
      ((message: string, _kind: MsgBoxKind) => {
        this.notify(message, _kind === 'critical' ? 'error' : _kind === 'exclamation' ? 'warning' : 'info');
      });
    this.legacyResolveUpload = options.resolveUpload;
  }

  private readonly legacyResolveUpload?: (pathOrKey: string) => File | undefined;

  bindFileSystem(fs: FileSystemBridge): void {
    this.fs = fs;
  }

  registerUploadPath(virtualPath: string, file: File): void {
    this.uploadFiles.set(cleanTrim(virtualPath), file);
  }

  resolveUpload(pathOrKey: string): File | undefined {
    const key = cleanTrim(pathOrKey);
    return this.legacyResolveUpload?.(key) ?? this.uploadFiles.get(key);
  }

  notify(message: string, severity: RuntimeNotifySeverity = 'info'): void {
    this.notifyFn(message, severity);
  }

  setSheet(sheet: WorksheetAdapter): void {
    this.sheets.set(sheet.name, sheet);
    this.hf = null;
  }

  getSheet(name: string): WorksheetAdapter {
    const ws = this.sheets.get(name);
    if (!ws) {
      throw new Error(`Sheet not found: ${name}`);
    }
    return ws;
  }

  tryGetSheet(name: string): WorksheetAdapter | undefined {
    return this.sheets.get(name);
  }

  hasSheet(name: string): boolean {
    return this.sheets.has(name);
  }

  setSheetByName(name: string, ws: WorksheetAdapter): void {
    this.sheets.set(name, ws);
    this.hf = null;
  }

  static async openUploadWorkbook(file: File): Promise<Map<string, WorksheetAdapter>> {
    const buffer = await file.arrayBuffer();
    const workbook = XLSX.read(buffer, { type: 'array', cellDates: true });
    const result = new Map<string, WorksheetAdapter>();
    for (const sheetName of workbook.SheetNames) {
      const sheet = workbook.Sheets[sheetName];
      const matrix = xlsxSheetToMatrix(sheet);
      result.set(sheetName, WorksheetAdapter.fromMatrix(sheetName, matrix));
    }
    return result;
  }

  async openWorkbookFromPath(pathOrKey: string): Promise<Map<string, WorksheetAdapter> | null> {
    const key = cleanTrim(pathOrKey);
    if (!key) {
      return null;
    }
    if (this.fs?.fileExists(key)) {
      const ext = this.fs.openWorkbook(key);
      const map = new Map<string, WorksheetAdapter>();
      for (const ws of ext.worksheets()) {
        map.set(ws.name, ws);
      }
      return map;
    }
    const file = this.resolveUpload(key);
    if (!file) {
      this.userMessage(`File not found:\n${key}`, 'exclamation');
      return null;
    }
    return WorkbookRuntime.openUploadWorkbook(file);
  }

  async openWorkbookFromFilterCell(
    filterSheet: WorksheetAdapter,
    row: number,
    col: number,
    missingMessage: string,
  ): Promise<Map<string, WorksheetAdapter> | null> {
    const pathKey = cleanTrim(filterSheet.get(row, col));
    if (!pathKey) {
      this.userMessage(missingMessage, 'exclamation');
      return null;
    }
    return this.openWorkbookFromPath(pathKey);
  }

  sheetNames(): string[] {
    return [...this.sheets.keys()];
  }

  static fromSheetMap(sheets: Record<string, WorksheetAdapter>, options?: WorkbookRuntimeOptions): WorkbookRuntime {
    const rt = new WorkbookRuntime(options);
    for (const ws of Object.values(sheets)) {
      rt.setSheet(ws);
    }
    return rt;
  }

  static loadFromXlsxBuffer(buffer: ArrayBuffer, options?: WorkbookRuntimeOptions): WorkbookRuntime {
    const wb = XLSX.read(buffer, { type: 'array', cellDates: true });
    const rt = new WorkbookRuntime(options);
    for (const name of wb.SheetNames) {
      const ws = wb.Sheets[name];
      const matrix = XLSX.utils.sheet_to_json(ws, {
        header: 1,
        defval: null,
        raw: false,
      }) as CellValue[][];
      rt.setSheet(WorksheetAdapter.fromMatrix(name, matrix));
    }
    return rt;
  }

  static loadExternalFromXlsxBuffer(filePath: string, buffer: ArrayBuffer): ExternalWorkbook {
    const wb = XLSX.read(buffer, { type: 'array', cellDates: true, cellStyles: true });
    const sheetMap = new Map<string, WorksheetAdapter>();
    for (const name of wb.SheetNames) {
      const ws = wb.Sheets[name];
      const matrix = XLSX.utils.sheet_to_json(ws, {
        header: 1,
        defval: null,
        raw: false,
      }) as CellValue[][];
      const adapter = WorksheetAdapter.fromMatrix(name, matrix);
      captureSheetLook(ws, adapter, matrix);
      sheetMap.set(name, adapter);
    }
    return {
      filePath,
      original: buffer,
      getSheet: (name) => sheetMap.get(name),
      worksheets: () => [...sheetMap.values()],
      close: () => undefined,
    };
  }

  refreshFormulaEngine(): void {
    const payload: Record<string, RawCellContent[][]> = {};
    for (const [name, ws] of this.sheets) {
      payload[name] = matrixToRaw(ws.toMatrix());
    }
    if (this.hf) {
      this.hf.destroy();
    }
    this.hf = HyperFormula.buildFromSheets(payload, { licenseKey: 'gpl-v3' });
  }

  /** User edit on a data cell: update sheet and recalculate dependent formulas when the engine is active. */
  setDataCell(sheetName: string, row: number, col: number, value: CellValue): void {
    const ws = this.getSheet(sheetName);
    ws.set(row, col, value);

    if (!this.hf) {
      return;
    }
    const sheetId = this.hf.getSheetId(sheetName);
    if (sheetId === undefined) {
      return;
    }
    const raw: RawCellContent =
      value === null || value === undefined
        ? ''
        : value instanceof Date
          ? value
          : (value as RawCellContent);
    const changes = this.hf.setCellContents({ sheet: sheetId, row: row - 1, col: col - 1 }, raw);
    this.applyHyperFormulaChanges(changes);
  }

  private applyHyperFormulaChanges(changes: ExportedChange[]): void {
    const hf = this.hf;
    if (!hf) {
      return;
    }
    for (const change of changes) {
      if (!('address' in change)) {
        continue;
      }
      const sheetName = hf.getSheetName(change.address.sheet);
      if (!sheetName) {
        continue;
      }
      const ws = this.tryGetSheet(sheetName);
      if (!ws) {
        continue;
      }
      ws.set(change.address.row + 1, change.address.col + 1, hfValueToCell(change.newValue));
    }
  }

  setFormula(sheetName: string, row: number, col: number, formulaString: string): void {
    if (!this.hf) {
      this.refreshFormulaEngine();
    }
    const hf = this.hf!;
    const sheetId = hf.getSheetId(sheetName);
    if (sheetId === undefined) {
      throw new Error(`HyperFormula sheet not found: ${sheetName}`);
    }
    const formula = toHyperFormulaSyntax(
      formulaString.startsWith('=') ? formulaString : `=${formulaString}`,
    );
    hf.setCellContents({ sheet: sheetId, row: row - 1, col: col - 1 }, formula);
    const val = hf.getCellValue({ sheet: sheetId, row: row - 1, col: col - 1 });
    const ws = this.getSheet(sheetName);
    ws.set(row, col, hfValueToCell(val));
    ws.setFormulaText(row, col, formulaString);
  }

  setFormulaFillDown(
    sheetName: string,
    col: number,
    startRow: number,
    endRow: number,
    seedFormula: string,
  ): void {
    for (let r = startRow; r <= endRow; r++) {
      const offset = r - startRow;
      const formula = offset === 0 ? seedFormula : shiftFormulaRows(seedFormula, offset);
      this.setFormula(sheetName, r, col, formula);
    }
  }

  pathHelpers = {
    normalize: normalizeSlashes,
    ensureTrailingSlash,
  };
}

/** Shifts row numbers in A1-style refs by `rowOffset` (for fill-down). */
export function shiftFormulaRows(formula: string, rowOffset: number): string {
  if (rowOffset === 0) {
    return formula;
  }
  return formula.replace(/(\$?)([A-Za-z]{1,3})(\$?)(\d+)/g, (match, colLock, colLetters, rowLock, rowNum) => {
    if (rowLock === '$') {
      return match;
    }
    return `${colLock}${colLetters}${rowLock}${Number(rowNum) + rowOffset}`;
  });
}
