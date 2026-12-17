import * as ExcelJSNs from 'exceljs';
import type { Workbook, Worksheet, Style, Borders, Border, Fill, Color } from 'exceljs';
import { cleanTrim, colLetterToIndex } from './excel-common';
import { headerRole, type ModuleSheetLayout, type SheetSection } from './module-sheet-layouts';
import { arrangeSourceVoyager, usesArrangedResultGrid } from './source-voyager-grid.utils';
import { buildSheetGrid } from './sheet-grid.utils';
import { applyAgingReportLook, applyReportPrintLayout, detectAgingLayout } from './client-report-look';
import type { CellValue, WorksheetAdapter } from './worksheet-adapter';

// CommonJS interop: the namespace object has no named exports under Node, only `default`.
const ExcelJS: typeof ExcelJSNs = ((ExcelJSNs as unknown as { default?: typeof ExcelJSNs }).default ??
  ExcelJSNs) as typeof ExcelJSNs;

export function createExportWorkbook(): Workbook {
  const wb = new ExcelJS.Workbook();
  wb.creator = 'Affordable Implementation Validation Tool';
  wb.created = new Date();
  return wb;
}

/** Cache of uploaded files already parsed for this export run (one parse per file). */
export type OriginalCache = Map<ArrayBuffer, Promise<Workbook>>;

export async function loadOriginal(buffer: ArrayBuffer, cache: OriginalCache): Promise<Workbook> {
  let p = cache.get(buffer);
  if (!p) {
    const wb = new ExcelJS.Workbook();
    p = wb.xlsx.load(buffer as ArrayBuffer).then(() => wb);
    cache.set(buffer, p);
  }
  return p;
}

/* ------------------------------------------------------------------ */
/* Colours                                                             */
/* ------------------------------------------------------------------ */

const FILL = {
  label: 'F6C6AD',
  section: '4E95D9',
  headerId: 'DAE9F8',
  headerCheck: 'D9F2D0',
  headerPlain: 'DCEAF7',
  pass: 'C6EFCE',
  fail: 'FFC7CE',
};

/** Interior colours are stored as "#RRGGBB" or "rgb(r, g, b)" — Excel needs plain "RRGGBB". */
export function toArgbHex(color: string): string | undefined {
  const c = color.trim();
  const rgb = c.match(/^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/i);
  if (rgb) {
    return [rgb[1], rgb[2], rgb[3]]
      .map((n) => Math.min(255, Number(n)).toString(16).padStart(2, '0'))
      .join('')
      .toUpperCase();
  }
  const hex = c.replace('#', '');
  if (/^[0-9a-f]{6}$/i.test(hex)) {
    return hex.toUpperCase();
  }
  if (/^[0-9a-f]{8}$/i.test(hex)) {
    return hex.slice(2).toUpperCase();
  }
  return undefined;
}

/* ------------------------------------------------------------------ */
/* Validation sheet (Excel tool look)                                  */
/* ------------------------------------------------------------------ */

type Side = 'thin' | 'medium';

function side(style: Side): Border {
  return { style, color: { argb: 'FF000000' } };
}

function borders(top: Side = 'thin', bottom: Side = 'thin', left: Side = 'thin', right: Side = 'thin'): Partial<Borders> {
  return { top: side(top), bottom: side(bottom), left: side(left), right: side(right) };
}

function mkStyle(opts: {
  fill?: string;
  bold?: boolean;
  size?: number;
  color?: string;
  horizontal?: 'left' | 'center' | 'right';
  wrap?: boolean;
  border?: Partial<Borders>;
}): Partial<Style> {
  const s: Partial<Style> = {
    font: {
      name: 'Calibri',
      size: opts.size ?? 12,
      bold: opts.bold ?? false,
      color: { argb: `FF${opts.color ?? '000000'}` },
    },
    alignment: { horizontal: opts.horizontal ?? 'center', vertical: 'middle', wrapText: opts.wrap ?? false },
  };
  if (opts.fill) {
    s.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: `FF${opts.fill}` } };
  }
  if (opts.border) {
    s.border = opts.border;
  }
  return s;
}

function excelValue(value: CellValue, formula: string | null): ExcelJSNs.CellValue {
  const plain: ExcelJSNs.CellValue =
    value === null || value === undefined || value === ''
      ? null
      : value instanceof Date
        ? value.toLocaleDateString('en-US')
        : (value as string | number | boolean);
  if (formula) {
    return { formula, result: (plain ?? '') as string | number | boolean } as ExcelJSNs.CellValue;
  }
  return plain;
}

function sectionAt(layout: ModuleSheetLayout, col: number): SheetSection | undefined {
  return layout.sections.find(
    (s) => col >= colLetterToIndex(s.startCol) && col <= colLetterToIndex(s.endCol),
  );
}

function summaryValue(ws: WorksheetAdapter, row: number): CellValue {
  for (const col of ['C', 'B', 'D', 'E']) {
    const v = ws.getCol(row, col);
    if (v !== null && v !== undefined && cleanTrim(v) !== '') {
      return v;
    }
  }
  return null;
}

function textLen(value: CellValue): number {
  return value === null || value === undefined ? 0 : String(value).length;
}

/** Validation sheet in the exact look of the Excel tool (count box, section bar, headers, TRUE/FALSE fills). */
export function addValidationSheet(wb: Workbook, destName: string, ws: WorksheetAdapter, layout: ModuleSheetLayout): void {
  const sh = wb.addWorksheet(destName, { views: [{ showGridLines: true }] });
  sh.properties.defaultRowHeight = 15.75;

  const firstCol = colLetterToIndex(layout.sections[0].startCol);
  let maxCol = colLetterToIndex(layout.sections[layout.sections.length - 1].endCol);
  for (const extra of layout.extras ?? []) {
    maxCol = Math.max(maxCol, colLetterToIndex(extra.endCol));
  }
  const lastRow = Math.max(ws.findLastUsedRow(), 6);
  const summaryEnd = colLetterToIndex(layout.summaryValueEnd ?? 'D');
  const widths: number[] = [];

  // ---- merges first, so styles written afterwards stick to every cell of the range ----
  for (let r = 1; r <= 3; r++) {
    sh.mergeCells(r, 1, r, 2);
    sh.mergeCells(r, 3, r, summaryEnd);
  }
  for (const section of layout.sections) {
    const start = colLetterToIndex(section.startCol);
    const end = colLetterToIndex(section.endCol);
    let groupStart = start;
    for (let c = start + 1; c <= end + 1; c++) {
      const g = c <= end ? cleanTrim(ws.get(5, c) ?? '') : 'END';
      if (g) {
        if (c - 1 > groupStart) {
          sh.mergeCells(5, groupStart, 5, c - 1);
        }
        groupStart = c;
      }
    }
  }

  const put = (r: number, c: number, value: ExcelJSNs.CellValue, style: Partial<Style>): void => {
    const cell = sh.getCell(r, c);
    cell.value = value;
    cell.style = style as Style;
  };
  const writable = (r: number, c: number): boolean => {
    const cell = sh.getCell(r, c);
    return !cell.isMerged || cell.master === cell;
  };

  // ---- rows 1-3: label | count box ----
  for (let r = 1; r <= 3; r++) {
    const top: Side = r === 1 ? 'medium' : 'thin';
    const bottom: Side = r === 3 ? 'medium' : 'thin';
    put(
      r,
      1,
      excelValue(ws.get(r, 1), null),
      mkStyle({ fill: FILL.label, bold: true, size: 13, horizontal: 'left', border: borders(top, bottom, 'medium', 'thin') }),
    );
    sh.getCell(r, 2).style = mkStyle({ fill: FILL.label, bold: true, size: 13, border: borders(top, bottom, 'thin', 'thin') }) as Style;
    for (let c = 3; c <= summaryEnd; c++) {
      const style = mkStyle({
        bold: true,
        size: 13,
        horizontal: 'left',
        border: borders(top, bottom, 'thin', c === summaryEnd ? 'medium' : 'thin'),
      });
      if (c === 3) {
        put(r, c, excelValue(summaryValue(ws, r), null), style);
      } else {
        sh.getCell(r, c).style = style as Style;
      }
    }
  }

  // ---- row 5: section bars ----
  for (const section of layout.sections) {
    const start = colLetterToIndex(section.startCol);
    const end = colLetterToIndex(section.endCol);
    let carry = '';
    for (let c = start; c <= end; c++) {
      const g = cleanTrim(ws.get(5, c) ?? '');
      if (g) {
        carry = g;
      }
      const style = mkStyle({
        fill: FILL.section,
        bold: true,
        size: 14,
        color: 'FFFFFF',
        border: borders('medium', 'medium', c === start ? 'medium' : 'thin', c === end ? 'medium' : 'thin'),
      });
      if (g || c === start) {
        put(5, c, carry || section.title, style);
      } else {
        sh.getCell(5, c).style = style as Style;
      }
    }
  }

  // ---- headers + data ----
  for (let c = firstCol; c <= maxCol; c++) {
    const section = sectionAt(layout, c);
    const extra = (layout.extras ?? []).find(
      (e) => c >= colLetterToIndex(e.startCol) && c <= colLetterToIndex(e.endCol),
    );
    if (!section && !extra) {
      widths[c] = 8.86;
      continue;
    }
    const headerRow = extra ? extra.headerRow : 6;
    const dataStart = extra ? extra.dataStartRow : 7;
    const headerText = cleanTrim(ws.get(headerRow, c) ?? '');
    let widest = headerText.length * 1.2;

    if (extra) {
      put(headerRow, c, excelValue(ws.get(headerRow, c), null), mkStyle({ fill: FILL.headerPlain, bold: true, size: 13, border: borders() }));
    } else if (section) {
      const role = headerRole(section, c, colLetterToIndex, headerText);
      const fill = role === 'id' ? FILL.headerId : role === 'check' ? FILL.headerCheck : FILL.headerPlain;
      put(6, c, excelValue(ws.get(6, c), null), mkStyle({ fill, bold: true, size: 13, wrap: true, border: borders('medium', 'medium') }));
    }

    for (let r = dataStart; r <= lastRow; r++) {
      if (!writable(r, c)) {
        continue;
      }
      const value = ws.get(r, c);
      widest = Math.max(widest, textLen(value));
      const text = cleanTrim(value ?? '').toUpperCase();
      let fill: string | undefined;
      const interior = ws.getInterior(r, c);
      if (interior) {
        fill = toArgbHex(interior);
      }
      if (!fill && section?.kind === 'validation') {
        if (text === 'TRUE' || text === 'YES') {
          fill = FILL.pass;
        } else if (text === 'FALSE' || text === 'NO') {
          fill = FILL.fail;
        }
      }
      const cellValue = excelValue(value, ws.getFormulaText(r, c));
      if (cellValue === null && !fill && !section) {
        continue;
      }
      put(r, c, cellValue, mkStyle({ fill, border: borders() }));
    }
    widths[c] = Math.min(Math.max(widest + 3, 13), 46);
  }

  for (let c = 1; c <= maxCol; c++) {
    sh.getColumn(c).width = widths[c] ?? 13;
  }
  sh.getRow(1).height = 17.25;
  sh.getRow(2).height = 17.25;
  sh.getRow(3).height = 18;
  sh.getRow(5).height = 19.5;
  sh.getRow(6).height = 18;
}

/**
 * Validation sheet in the same column order as the Results grid (Source | Voyager | Match per field).
 * Values are written as displayed (not formulas), because underlying source/voyager columns are omitted.
 */
export function addArrangedValidationSheet(
  wb: Workbook,
  destName: string,
  ws: WorksheetAdapter,
  layout: ModuleSheetLayout,
  moduleId: string,
): void {
  const grid = arrangeSourceVoyager(buildSheetGrid(ws, layout), moduleId);
  const sh = wb.addWorksheet(destName, { views: [{ showGridLines: true }] });
  sh.properties.defaultRowHeight = 15.75;

  const colCount = grid.columns.length;
  if (colCount === 0) {
    return;
  }

  const summaryEnd = colLetterToIndex(layout.summaryValueEnd ?? 'D');
  const widths: number[] = [];

  for (let r = 1; r <= 3; r++) {
    sh.mergeCells(r, 1, r, 2);
    sh.mergeCells(r, 3, r, summaryEnd);
  }

  let mergeStart = 1;
  for (const g of grid.groups) {
    if (g.span > 1) {
      sh.mergeCells(5, mergeStart, 5, mergeStart + g.span - 1);
    }
    const sectionEnd = mergeStart + g.span - 1;
    for (let i = 0; i < g.span; i++) {
      const col = mergeStart + i;
      const isFirst = col === mergeStart;
      const isLast = col === sectionEnd;
      const style = mkStyle({
        fill: FILL.section,
        bold: true,
        size: 14,
        color: 'FFFFFF',
        border: borders('medium', 'medium', isFirst ? 'medium' : 'thin', isLast ? 'medium' : 'thin'),
      });
      const cell = sh.getCell(5, col);
      cell.style = style as Style;
      if (isFirst) {
        cell.value = g.label || '';
      }
    }
    mergeStart += g.span;
  }

  const put = (r: number, c: number, value: ExcelJSNs.CellValue, style: Partial<Style>): void => {
    const cell = sh.getCell(r, c);
    cell.value = value;
    cell.style = style as Style;
  };

  for (let r = 1; r <= 3; r++) {
    const top: Side = r === 1 ? 'medium' : 'thin';
    const bottom: Side = r === 3 ? 'medium' : 'thin';
    put(
      r,
      1,
      excelValue(ws.get(r, 1), null),
      mkStyle({ fill: FILL.label, bold: true, size: 13, horizontal: 'left', border: borders(top, bottom, 'medium', 'thin') }),
    );
    sh.getCell(r, 2).style = mkStyle({ fill: FILL.label, bold: true, size: 13, border: borders(top, bottom, 'thin', 'thin') }) as Style;
    for (let sc = 3; sc <= summaryEnd; sc++) {
      const style = mkStyle({
        bold: true,
        size: 13,
        horizontal: 'left',
        border: borders(top, bottom, 'thin', sc === summaryEnd ? 'medium' : 'thin'),
      });
      if (sc === 3) {
        put(r, sc, excelValue(summaryValue(ws, r), null), style);
      } else {
        sh.getCell(r, sc).style = style as Style;
      }
    }
  }

  for (let ci = 0; ci < colCount; ci++) {
    const col = grid.columns[ci];
    const exportCol = ci + 1;
    const header = col.header.trim();
    const fill =
      col.role === 'check' ? FILL.headerCheck : col.role === 'id' ? FILL.headerId : FILL.headerPlain;
    put(6, exportCol, header, mkStyle({ fill, bold: true, size: 13, wrap: true, border: borders('medium', 'medium') }));
    let widest = header.length * 1.2;

    for (let ri = 0; ri < grid.dataRowNumbers.length; ri++) {
      const wsRow = grid.dataRowNumbers[ri];
      const display = grid.rows[ri]?.[ci];
      let value: CellValue = display?.text ?? '';
      if (col.colIndex != null) {
        value = ws.get(wsRow, col.colIndex);
      }
      widest = Math.max(widest, textLen(value), (display?.text ?? '').length);

      const text = (display?.text ?? cleanTrim(value ?? '')).toUpperCase();
      let cellFill: string | undefined;
      const interior = display?.fill ?? (col.colIndex != null ? ws.getInterior(wsRow, col.colIndex) : null);
      if (interior) {
        cellFill = toArgbHex(interior);
      }
      if (!cellFill && col.role === 'check') {
        if (text === 'TRUE' || text === 'YES') {
          cellFill = FILL.pass;
        } else if (text === 'FALSE' || text === 'NO') {
          cellFill = FILL.fail;
        }
      }

      put(wsRow, exportCol, excelValue(value, null), mkStyle({ fill: cellFill, border: borders() }));
    }
    widths[exportCol] = Math.min(Math.max(widest + 3, 13), col.wide ? 46 : 40);
  }

  for (let i = 1; i <= colCount; i++) {
    sh.getColumn(i).width = widths[i] ?? 13;
  }
  sh.getRow(1).height = 17.25;
  sh.getRow(2).height = 17.25;
  sh.getRow(3).height = 18;
  sh.getRow(5).height = 19.5;
  sh.getRow(6).height = 18;
}

export { usesArrangedResultGrid };

/* ------------------------------------------------------------------ */
/* Source sheets: copied exactly as uploaded                           */
/* ------------------------------------------------------------------ */

const THEME_FALLBACK: Record<number, string> = { 0: 'FFFFFFFF', 1: 'FF000000' };

/** Colour with a theme reference -> plain ARGB (the export workbook has a different theme). */
function resolveColor(color: Partial<Color> | undefined, override?: string): Partial<Color> | undefined {
  if (!color) {
    return color;
  }
  const c = color as { theme?: number; argb?: string };
  if (c.theme === undefined) {
    return color;
  }
  if (override) {
    return { argb: `FF${override}` };
  }
  return { argb: THEME_FALLBACK[c.theme] ?? 'FF000000' };
}

function cloneStyle(style: Partial<Style>, themeFill: string | undefined): Partial<Style> {
  const s = JSON.parse(JSON.stringify(style ?? {})) as Partial<Style>;
  if (s.font) {
    // Uploaded Voyager/compliance sheets often carry strikethrough theme fonts — drop for export.
    s.font.strike = false;
    if (s.font.color) {
      s.font.color = resolveColor(s.font.color) as Partial<Color>;
    }
  }
  if (s.fill && s.fill.type === 'pattern') {
    const f = s.fill as ExcelJSNs.FillPattern;
    const fg = f.fgColor as { theme?: number } | undefined;
    if (fg?.theme !== undefined) {
      if (themeFill) {
        f.fgColor = { argb: `FF${themeFill}` };
      } else {
        delete (f as { fgColor?: unknown }).fgColor;
        f.pattern = 'none';
      }
    }
    const bg = f.bgColor as { theme?: number } | undefined;
    if (bg?.theme !== undefined) {
      f.bgColor = resolveColor(f.bgColor) as Partial<Color>;
    }
  }
  if (s.border) {
    for (const key of ['top', 'bottom', 'left', 'right', 'diagonal'] as const) {
      const b = s.border[key];
      if (b?.color) {
        b.color = resolveColor(b.color) as Partial<Color>;
      }
    }
  }
  return s;
}

function plainValue(value: ExcelJSNs.CellValue): ExcelJSNs.CellValue {
  if (value && typeof value === 'object' && !(value instanceof Date)) {
    const v = value as unknown as Record<string, unknown>;
    if ('formula' in v || 'sharedFormula' in v) {
      // keep the calculated value, not the (possibly external) formula
      return (v['result'] ?? null) as ExcelJSNs.CellValue;
    }
  }
  return value;
}

/**
 * Copy one sheet of an uploaded workbook into the export workbook exactly as uploaded:
 * values (original types), number formats, fonts, borders, fills, alignment, merges,
 * column widths, row heights, frozen panes.
 */
export function copySheetAsUploaded(
  wb: Workbook,
  destName: string,
  src: Worksheet,
  adapter?: WorksheetAdapter,
): void {
  const dest = wb.addWorksheet(destName);
  const origin = adapter?.meta.origin ?? { r0: 0, c0: 0 };

  if (src.properties.defaultRowHeight) {
    dest.properties.defaultRowHeight = src.properties.defaultRowHeight;
  }
  if (src.properties.defaultColWidth) {
    dest.properties.defaultColWidth = src.properties.defaultColWidth;
  }
  dest.views = JSON.parse(JSON.stringify(src.views ?? [])) as Worksheet['views'];

  for (let c = 1; c <= src.columnCount; c++) {
    const sc = src.getColumn(c);
    const dc = dest.getColumn(c);
    if (sc.width) {
      dc.width = sc.width;
    }
    if (sc.hidden) {
      dc.hidden = true;
    }
  }

  for (const range of (src.model as { merges?: string[] }).merges ?? []) {
    dest.mergeCells(range);
  }

  src.eachRow({ includeEmpty: true }, (row, rowNumber) => {
    const dr = dest.getRow(rowNumber);
    if (row.height) {
      dr.height = row.height;
    }
    if (row.hidden) {
      dr.hidden = true;
    }
    row.eachCell({ includeEmpty: true }, (cell, colNumber) => {
      const dc = dr.getCell(colNumber);
      if (!cell.isMerged || cell.master === cell) {
        dc.value = plainValue(cell.value);
      }
      const themeFill = adapter?.getInterior(rowNumber - origin.r0, colNumber - origin.c0);
      dc.style = cloneStyle(cell.style, themeFill ? toArgbHex(themeFill) : undefined) as Style;
    });
  });
}

/** Fallback when the original file is not available: values plus whatever look was captured. */
export function addPlainSheet(wb: Workbook, destName: string, ws: WorksheetAdapter): void {
  const sh = wb.addWorksheet(destName);
  const matrix = ws.toMatrix();
  const { colWidths, merges, rowHeights } = ws.meta;
  (merges ?? []).forEach((m) => sh.mergeCells(m.r1, m.c1, m.r2, m.c2));
  matrix.forEach((row, ri) => {
    row.forEach((v, ci) => {
      const color = ws.getInterior(ri + 1, ci + 1);
      const fill = color ? toArgbHex(color) : undefined;
      if ((v === null || v === undefined || v === '') && !fill) {
        return;
      }
      const cell = sh.getCell(ri + 1, ci + 1);
      if (!cell.isMerged || cell.master === cell) {
        cell.value = excelValue(v, null);
      }
      const numFmt = typeof v === 'number' ? ws.meta.numFmts?.[`${ri + 1},${ci + 1}`] : undefined;
      if (numFmt) {
        cell.numFmt = numFmt;
      }
      if (fill) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: `FF${fill}` } } as Fill;
      }
    });
  });
  (colWidths ?? []).forEach((w, i) => {
    if (w) {
      sh.getColumn(i + 1).width = w;
    }
  });
  for (const [row, hpt] of Object.entries(rowHeights ?? {})) {
    sh.getRow(Number(row)).height = hpt;
  }
  // A Voyager "A/R Aging Report" uploaded as .xls arrives without fonts / borders / alignment:
  // give it the report's look and print layout so the compliance sheet reads like the original.
  try {
    const aging = detectAgingLayout(sh);
    if (aging) {
      applyAgingReportLook(sh, {
        ...aging,
        lastRow: sh.rowCount,
        lastCol: sh.columnCount,
      });
      applyReportPrintLayout(sh, aging.headerTop, aging.headerBottom);
    }
  } catch (err) {
    console.warn('[Export] could not apply the A/R Aging look to', destName, err);
  }
}
