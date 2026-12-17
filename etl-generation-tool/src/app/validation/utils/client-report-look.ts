import type { PaperSize, Worksheet } from 'exceljs';
import { colLetterToIndex } from './excel-common';
import { cellText } from './client-validation-report-export.common';

const REPORT_FONT = 'Arial';
const THIN_GREY = { style: 'thin', color: { argb: 'FF7F7F7F' } } as const;

export interface AgingLayout {
  headerTop: number;
  headerBottom: number;
  unitCol: number;
  nameCol: number;
}

export interface AgingLookOptions extends AgingLayout {
  lastRow: number;
  lastCol: number;
}

/** "A20:B22" style ranges of the sheet's merged cells. */
function mergeRanges(ws: Worksheet): { top: number; left: number; bottom: number; right: number }[] {
  const raw = (ws.model as { merges?: string[] }).merges ?? [];
  const out: { top: number; left: number; bottom: number; right: number }[] = [];
  for (const range of raw) {
    const m = /^([A-Z]+)(\d+):([A-Z]+)(\d+)$/.exec(range);
    if (m) {
      out.push({
        left: colLetterToIndex(m[1]),
        top: Number(m[2]),
        right: colLetterToIndex(m[3]),
        bottom: Number(m[4]),
      });
    }
  }
  return out;
}

/**
 * Finds the column header of a Voyager "A/R Aging Report" sheet (first row with an "Apt Nbr" cell next
 * to a "Name" cell) and how many rows the merged header spans. Null for any other kind of sheet.
 */
export function detectAgingLayout(ws: Worksheet): AgingLayout | null {
  if (!/a\/r\s*aging/i.test(cellText(ws.getCell(1, 1)))) {
    return null;
  }
  const norm = (c: number, r: number): string => cellText(ws.getCell(r, c)).replace(/\s+/g, ' ').toLowerCase();
  const lastRow = Math.min(ws.rowCount, 80);
  const lastCol = Math.min(ws.columnCount, 80);
  for (let r = 1; r <= lastRow; r++) {
    for (let c = 1; c <= lastCol; c++) {
      if (!/^apt\s*nbr$/.test(norm(c, r))) {
        continue;
      }
      for (let n = c + 1; n <= lastCol; n++) {
        if (/^name$/.test(norm(n, r))) {
          let bottom = r;
          for (const m of mergeRanges(ws)) {
            if (m.top === r && m.left === c) {
              bottom = Math.max(bottom, m.bottom);
            }
          }
          return { headerTop: r, headerBottom: bottom, unitCol: c, nameCol: n };
        }
      }
    }
  }
  return null;
}

/**
 * .xls uploads reach us without fonts, borders or alignment (the format is converted cell by cell).
 * Re-creates the look of the Voyager A/R Aging report: small Arial text, bold title / section /
 * column headers over a grey band, right-aligned amounts, bold "Apt: n Total:" rows with a rule above.
 */
export function applyAgingReportLook(ws: Worksheet, o: AgingLookOptions): void {
  for (let r = 1; r <= o.lastRow; r++) {
    const first = cellText(ws.getCell(r, o.unitCol));
    let label = '';
    for (let c = 1; c <= o.lastCol && label === ''; c++) {
      label = cellText(ws.getCell(r, c));
    }
    const isHeader = r >= o.headerTop && r <= o.headerBottom;
    const isTotal = /total:?\s*$/i.test(label) && !isHeader;
    const isSection =
      !isHeader && !isTotal && r > 1 && /\(\d{3,}\)\s*$/.test(first) && cellText(ws.getCell(r, o.nameCol)) === '';

    for (let c = 1; c <= o.lastCol; c++) {
      const cell = ws.getCell(r, c);
      if (cell.isMerged && cell.master && cell.master.address !== cell.address && !isHeader && !isTotal) {
        continue;
      }
      const isNumber = typeof cell.value === 'number';
      cell.font = {
        name: REPORT_FONT,
        size: r === 1 ? 12 : isSection ? 9 : 8,
        bold: r === 1 || isHeader || isTotal || isSection,
      };
      if (isHeader) {
        cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE7E6E6' } };
        cell.border = { top: THIN_GREY, bottom: THIN_GREY };
      } else if (isTotal) {
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
        cell.border = { top: THIN_GREY };
      } else if (r === 4) {
        cell.alignment = { vertical: 'top', horizontal: 'left', wrapText: true };
      } else if (isNumber) {
        cell.alignment = { horizontal: 'right', vertical: 'middle' };
      } else {
        cell.alignment = { horizontal: 'left', vertical: 'middle' };
      }
    }
  }
}

/** Landscape, one page wide, column headers repeated on every printed page. */
export function applyReportPrintLayout(ws: Worksheet, headerTop: number, headerBottom: number): void {
  ws.pageSetup = {
    ...ws.pageSetup,
    orientation: 'landscape',
    paperSize: 1 as unknown as PaperSize, // US Letter
    fitToPage: true,
    fitToWidth: 1,
    fitToHeight: 0,
    horizontalCentered: true,
    margins: { left: 0.4, right: 0.4, top: 0.5, bottom: 0.5, header: 0.25, footer: 0.25 },
    printTitlesRow: `${headerTop}:${headerBottom}`,
  };
}
