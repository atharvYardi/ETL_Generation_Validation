import type { Worksheet } from 'exceljs';
import * as ExcelJSNs from 'exceljs';
import { excelJsWorkbookFromUploadBuffer } from './upload-buffer-to-exceljs';
import { cleanTrim } from './excel-common';
import { WorksheetAdapter, type CellValue } from './worksheet-adapter';

const ExcelJS: typeof ExcelJSNs = ((ExcelJSNs as unknown as { default?: typeof ExcelJSNs }).default ??
  ExcelJSNs) as typeof ExcelJSNs;

/** Filled by an export so callers can compare the file with the rows the grid shows. */
export interface ClientExportStats {
  /** Rows shown in the grid. */
  uiRows: number;
  /** Grid rows that were written into the client file. */
  exportedRows: number;
  /** Grid rows with no matching line in the client file (e.g. file replaced after validation). */
  missingRows: { unit: string; tenant: string; sheetRow: number }[];
}

export function fillExportStats(
  stats: ClientExportStats | undefined,
  uiRows: { sourceSheetRow: number; sourceUnit: string; personName: string }[],
  placed: Set<number>,
): void {
  if (!stats) {
    return;
  }
  stats.uiRows = uiRows.length;
  stats.exportedRows = uiRows.filter((r) => placed.has(r.sourceSheetRow)).length;
  stats.missingRows = uiRows
    .filter((r) => !placed.has(r.sourceSheetRow))
    .map((r) => ({ unit: r.sourceUnit, tenant: r.personName, sheetRow: r.sourceSheetRow }));
}

export function cloneCellStyle(from: ExcelJSNs.Cell, to: ExcelJSNs.Cell): void {
  if (!from.style) {
    return;
  }
  to.style = JSON.parse(JSON.stringify(from.style));
}

export function setHeaderCell(
  ws: Worksheet,
  row: number,
  col: number,
  text: string,
  styleFrom?: ExcelJSNs.Cell,
): void {
  const cell = ws.getCell(row, col);
  cell.value = text;
  if (styleFrom) {
    cloneCellStyle(styleFrom, cell);
  }
}

export interface MergeRange {
  top: number;
  left: number;
  bottom: number;
  right: number;
}

/** Plain copy of a cell style (cell objects keep their address when columns are spliced, styles move). */
export function snapshotStyle(cell: ExcelJSNs.Cell): Partial<ExcelJSNs.Style> {
  return cell.style ? JSON.parse(JSON.stringify(cell.style)) : {};
}

export function applyStyleSnapshot(cell: ExcelJSNs.Cell, style: Partial<ExcelJSNs.Style>): void {
  cell.style = JSON.parse(JSON.stringify(style));
}

/**
 * ExcelJS `spliceColumns` copies values/styles cell by cell and writes through merged cells, which
 * corrupts merged titles. Remove merges before inserting columns and put them back afterwards.
 */
export function detachMerges(ws: Worksheet): MergeRange[] {
  const raw = Object.values((ws as unknown as { _merges?: Record<string, MergeRange> })._merges ?? {});
  const merges = raw.map((m) => ({ top: m.top, left: m.left, bottom: m.bottom, right: m.right }));
  for (const m of merges) {
    ws.unMergeCells(m.top, m.left, m.bottom, m.right);
  }
  return merges;
}

/** Re-apply merges, shifted for columns inserted after `afterCol` (original column numbers). */
export function reattachMerges(
  ws: Worksheet,
  merges: MergeRange[],
  insertions: { afterCol: number; count: number }[],
): void {
  const shift = (col: number): number =>
    col + insertions.reduce((sum, ins) => (ins.afterCol < col ? sum + ins.count : sum), 0);
  for (const m of merges) {
    try {
      ws.mergeCells(m.top, shift(m.left), m.bottom, shift(m.right));
    } catch (err) {
      console.warn('[ClientValidationReport] could not restore merged range', m, err);
    }
  }
}

export function insertColumnsAfter(ws: Worksheet, afterCol: number, count: number): void {
  if (count <= 0) {
    return;
  }
  ws.spliceColumns(afterCol + 1, 0, ...Array.from({ length: count }, () => []));
}

export function adapterFromExcelSheet(ws: Worksheet): WorksheetAdapter {
  const matrix: unknown[][] = [];
  ws.eachRow({ includeEmpty: true }, (row, rowNumber) => {
    const line: unknown[] = [];
    row.eachCell({ includeEmpty: true }, (cell, colNumber) => {
      while (line.length < colNumber - 1) {
        line.push(null);
      }
      line[colNumber - 1] = cell.value;
    });
    while (matrix.length < rowNumber) {
      matrix.push([]);
    }
    matrix[rowNumber - 1] = line;
  });
  return WorksheetAdapter.fromMatrix(ws.name, matrix as CellValue[][]);
}

export function loadClientWorkbook(sourceBuffer: ArrayBuffer): ExcelJSNs.Workbook {
  return excelJsWorkbookFromUploadBuffer(sourceBuffer);
}

export function cellText(cell: ExcelJSNs.Cell): string {
  return cleanTrim(String(cell.text ?? cell.value ?? ''));
}

/** Throws when the generated file is empty or isn't a zip-based .xlsx (blank / corrupted guard). */
export function assertValidXlsxBuffer(buffer: ArrayBuffer | null | undefined): void {
  if (!buffer || buffer.byteLength === 0) {
    throw new Error('Export produced an empty file.');
  }
  const sig = new Uint8Array(buffer, 0, Math.min(4, buffer.byteLength));
  if (sig.length < 2 || sig[0] !== 0x50 || sig[1] !== 0x4b) {
    throw new Error('Export produced an invalid .xlsx file (missing zip signature).');
  }
}

export async function writeWorkbookBuffer(wb: ExcelJSNs.Workbook): Promise<ArrayBuffer> {
  const out = await wb.xlsx.writeBuffer();
  if (out instanceof ArrayBuffer) {
    return out;
  }
  const bytes = out as Uint8Array;
  return bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
}
