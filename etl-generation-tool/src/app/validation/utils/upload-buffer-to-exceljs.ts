import * as ExcelJSNs from 'exceljs';
import * as XLSX from 'xlsx';

const ExcelJS: typeof ExcelJSNs = ((ExcelJSNs as unknown as { default?: typeof ExcelJSNs }).default ??
  ExcelJSNs) as typeof ExcelJSNs;

/** Load .xls / .xlsx / .xlsm uploads into ExcelJS (ExcelJS alone only reads zip-based xlsx). */
export function excelJsWorkbookFromUploadBuffer(buffer: ArrayBuffer): ExcelJSNs.Workbook {
  const xwb = XLSX.read(buffer, { type: 'array', cellDates: true, cellStyles: true });
  const out = new ExcelJS.Workbook();
  out.creator = 'Affordable Implementation Validation Tool';

  for (const sheetName of xwb.SheetNames) {
    const xws = xwb.Sheets[sheetName];
    if (!xws) {
      continue;
    }
    const ws = out.addWorksheet(sheetName);
    const ref = xws['!ref'];
    if (!ref) {
      continue;
    }
    const range = XLSX.utils.decode_range(ref);

    for (let r = range.s.r; r <= range.e.r; r++) {
      const er = ws.getRow(r + 1);
      const xlsxRow = xws['!rows']?.[r];
      if (xlsxRow?.hpt) {
        er.height = xlsxRow.hpt;
      }
    }

    for (let c = range.s.c; c <= range.e.c; c++) {
      const colMeta = xws['!cols']?.[c];
      if (colMeta?.wch) {
        ws.getColumn(c + 1).width = colMeta.wch;
      }
    }

    for (const merge of xws['!merges'] ?? []) {
      ws.mergeCells(
        merge.s.r + 1,
        merge.s.c + 1,
        merge.e.r + 1,
        merge.e.c + 1,
      );
    }

    for (let r = range.s.r; r <= range.e.r; r++) {
      for (let c = range.s.c; c <= range.e.c; c++) {
        const addr = XLSX.utils.encode_cell({ r, c });
        const xcell = xws[addr] as XLSX.CellObject | undefined;
        if (!xcell || xcell.v === undefined) {
          continue;
        }
        const cell = ws.getCell(r + 1, c + 1);
        cell.value = xcell.v as ExcelJSNs.CellValue;
        if (typeof xcell.z === 'string') {
          cell.numFmt = xcell.z;
        }
        const style = xcell.s as { fgColor?: { rgb?: string } } | undefined;
        const rgb = style?.fgColor?.rgb;
        if (rgb && /^[0-9A-Fa-f]{6}$/.test(rgb)) {
          cell.fill = {
            type: 'pattern',
            pattern: 'solid',
            fgColor: { argb: `FF${rgb.toUpperCase()}` },
          };
        }
      }
    }
  }

  return out;
}
