import { readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import { describe, expect, it } from 'vitest';
import { WorkbookRuntime, toHyperFormulaSyntax } from '../workbook-runtime';
import { sanitizeTemplateSheet } from '../../utils/template-sanitize';
import { MemoryFileSystemBridge } from '../test-memory-fs';
import { WorksheetAdapter, type CellValue } from '../../utils/worksheet-adapter';
import { runUnitTypeValidation } from './unit-type.macro';
import { exportSelectedWorkbook } from './export-source-sheets.macro';
import type { Workbook } from 'exceljs';
import { BrowserFileSystemBridge } from '../browser-file-system-bridge';
import { createExportWorkbook, loadOriginal } from '../../utils/excel-export';

type TemplateCell = CellValue | { f: string };

function loadSanitizedTemplate(): Record<string, WorksheetAdapter> {
  const raw = JSON.parse(
    readFileSync(resolve('public/assets/validation/platforms/realpage/workbook-template.json'), 'utf8'),
  ) as Record<string, TemplateCell[][]>;
  const out: Record<string, WorksheetAdapter> = {};
  for (const [name, rows] of Object.entries(raw)) {
    const matrix = rows.map((row) =>
      row.map((c) => (c && typeof c === 'object' && 'f' in c ? String(c.f) : (c as CellValue))),
    );
    sanitizeTemplateSheet(name, matrix);
    out[name] = WorksheetAdapter.fromMatrix(name, matrix);
  }
  return out;
}

describe('toHyperFormulaSyntax', () => {
  it('turns bare TRUE/FALSE into function calls but keeps quoted text', () => {
    expect(toHyperFormulaSyntax('=IF(B7=FALSE,FALSE,"FALSE")')).toBe('=IF(B7=FALSE(),FALSE(),"FALSE")');
    expect(toHyperFormulaSyntax('=COUNTIF(A7:G7,FALSE)=0')).toBe('=COUNTIF(A7:G7,FALSE())=0');
    expect(toHyperFormulaSyntax('=TRUE()')).toBe('=TRUE()');
  });
});

describe('sanitized template', () => {
  it('starts empty like a fresh Excel tool', () => {
    const sheets = loadSanitizedTemplate();
    expect(sheets['Security Deposit'].findLastUsedRow()).toBe(6);
    expect(sheets['Unit'].lastUsedRowInCol(1)).toBe(6);
    expect(sheets['Unit Type'].getCol(2, 'C')).toBeFalsy();
    for (const [sheet, rows] of [
      ['Main_Filter', [5, 8, 11]],
      ['Filter', [8, 11, 17, 20, 26, 29]],
    ] as const) {
      for (const row of rows) {
        expect(sheets[sheet].getCol(row, 'AA')).toBe(false);
      }
    }
    expect(sheets['Main_Filter'].getCol(8, 'D')).toBeFalsy();
    expect(sheets['Filter'].getCol(26, 'D')).toBeFalsy();
  });
});

describe('Unit Type validation (Main_Filter AA11)', () => {
  it('compares compliance workbook vs voyager and counts rows', () => {
    const fs = new MemoryFileSystemBridge();
    fs.register({
      filePath: 'virtual/matrix/pm.xlsx',
      sheets: {
        Sheet1: [[], [], [], [], ['Property Code', 'Property Name'], ['abc', 'ABC Apartments']],
      },
    });
    fs.register({
      filePath: 'virtual/compliance/abc.xlsx',
      sheets: {
        'Property Control': [[], [], [null, 'abc']],
        'AMI & Unit Type Mapping': [
          ['Voyager Unit Type', 'Description', 'Bedroom Size', 'Bathroom Size', 'Square Footage'],
          ['1BR', '1 Bed', 1, 1, 700],
          ['1BR', '1 Bed', 1, 1, 700],
          ['2BR', '2 Bed', 2, 2, 900],
        ],
      },
    });
    fs.register({
      filePath: 'virtual/voyager/vt.xlsx',
      sheets: {
        Sheet1: [
          ['Unit Type Report'],
          ['property=abc'],
          [],
          ['Property', 'Unit Type', 'Description', 'Sqft', 'Rooms', 'Baths'],
          ['abc', '1BR', '1 Bed', 700, 1, 1],
          ['abc', '2BR', '2 Bed', 950, 2, 2],
        ],
      },
    });

    const runtime = WorkbookRuntime.fromSheetMap(loadSanitizedTemplate(), { fs });
    const main = runtime.getSheet('Main_Filter');
    main.setCol(11, 'AA', true);
    main.setCol(11, 'D', 'virtual/matrix/');
    main.setCol(14, 'D', 'virtual/compliance/');
    main.setCol(11, 'L', 'virtual/voyager/vt.xlsx');

    runUnitTypeValidation(runtime);

    const ws = runtime.getSheet('Unit Type');
    expect(ws.getCol(2, 'C')).toBe(2);
    expect(ws.getCol(3, 'C')).toBe(2);
    expect(ws.getCol(7, 'J')).toBe('1BR');
    expect(ws.getCol(7, 'A')).toBe(true);
    expect(ws.getCol(7, 'E')).toBe(true);
    // 2BR: voyager sqft 950 vs compliance 900 → Sqft check fails
    expect(ws.getCol(8, 'D')).toBe(false);
    expect(ws.getCol(8, 'B')).toBe(true);
  });

  it('runs without a Property Matrix (the matrix only names the property in a blank description)', () => {
    const fs = new MemoryFileSystemBridge();
    fs.register({
      filePath: 'virtual/compliance/abc.xlsx',
      sheets: {
        'Property Control': [[], [], [null, 'abc']],
        'AMI & Unit Type Mapping': [
          ['Voyager Unit Type', 'Description', 'Bedroom Size', 'Bathroom Size', 'Square Footage'],
          ['1BR', '', 1, 1, 700],
        ],
      },
    });
    fs.register({
      filePath: 'virtual/voyager/vt.xlsx',
      sheets: {
        Sheet1: [
          ['Unit Type Report'],
          ['property=abc'],
          [],
          ['Property', 'Unit Type', 'Description', 'Sqft', 'Rooms', 'Baths'],
          ['abc', '1BR', 'abc 1 Bed 1 Bath', 700, 1, 1],
        ],
      },
    });

    const runtime = WorkbookRuntime.fromSheetMap(loadSanitizedTemplate(), { fs });
    const main = runtime.getSheet('Main_Filter');
    main.setCol(11, 'AA', true);
    // no Property Matrix: Main_Filter!D11 stays empty
    main.setCol(14, 'D', 'virtual/compliance/');
    main.setCol(11, 'L', 'virtual/voyager/vt.xlsx');

    runUnitTypeValidation(runtime);

    const ws = runtime.getSheet('Unit Type');
    expect(ws.getCol(7, 'J')).toBe('1BR');
    expect(ws.getCol(7, 'K')).toBe('abc 1 Bed 1 Bath'); // the property code stands in for the missing name
    expect(ws.getCol(7, 'A')).toBe(true);
  });

  it('treats Voyager decimal strings and trimmed bedroom counts as matching', () => {
    const fs = new MemoryFileSystemBridge();
    fs.register({
      filePath: 'virtual/matrix/pm.xlsx',
      sheets: {
        Sheet1: [[], [], [], [], ['Property Code', 'Property Name'], ['b09', 'Country Club']],
      },
    });
    fs.register({
      filePath: 'virtual/compliance/b09.xlsx',
      sheets: {
        'Property Control': [[], [], [null, '']],
        'AMI & Unit Type Mapping': [
          ['Voyager Unit Type', 'Description', 'Bedroom Size', 'Bathroom Size', 'Square Footage'],
          ['b09_01A', '01A: Studio, 1 Bath', '0 ', '1', 625],
        ],
      },
    });
    fs.register({
      filePath: 'virtual/voyager/vt.xlsx',
      sheets: {
        Sheet1: [
          ['Unit Type Report'],
          ['property=b09'],
          [],
          [],
          [],
          ['Property', 'Unit Type', 'Description', 'Sqft', 'Rooms', 'Baths'],
          ['b09', 'b09_01A', '01A: Studio, 1 Bath', '625.000000', '0', '1.000000'],
        ],
      },
    });

    const runtime = WorkbookRuntime.fromSheetMap(loadSanitizedTemplate(), { fs });
    const main = runtime.getSheet('Main_Filter');
    main.setCol(11, 'D', 'virtual/matrix/');
    main.setCol(14, 'D', 'virtual/compliance/');
    main.setCol(11, 'L', 'virtual/voyager/vt.xlsx');

    runUnitTypeValidation(runtime);

    const ws = runtime.getSheet('Unit Type');
    expect(ws.getCol(7, 'A')).toBe(true);
    expect(ws.getCol(7, 'D')).toBe(true);
    expect(ws.getCol(7, 'E')).toBe(true);
    expect(ws.getCol(7, 'F')).toBe(true);
  });

  it('exports the Excel-style report: styled Unit Type sheet + AMI_UnitType_Mapping + Voyager_Report', async () => {
    const fs = new MemoryFileSystemBridge();
    fs.register({
      filePath: 'virtual/matrix/pm.xlsx',
      sheets: { Sheet1: [[], [], [], [], ['Property Code', 'Property Name'], ['abc', 'ABC Apartments']] },
    });
    fs.register({
      filePath: 'virtual/compliance/abc.xlsx',
      sheets: {
        'Property Control': [[], [], [null, 'abc']],
        'AMI & Unit Type Mapping': [
          ['Voyager Unit Type', 'Description', 'Bedroom Size', 'Bathroom Size', 'Square Footage'],
          ['1BR', '1 Bed', 1, 1, 700],
        ],
      },
    });
    fs.register({
      filePath: 'virtual/voyager/vt.xlsx',
      sheets: {
        Sheet1: [
          ['Unit Type Report'],
          ['property=abc'],
          [],
          ['Property', 'Unit Type', 'Description', 'Sqft', 'Rooms', 'Baths'],
          ['abc', '1BR', '1 Bed', 700, 1, 1],
        ],
      },
    });
    const runtime = WorkbookRuntime.fromSheetMap(loadSanitizedTemplate(), { fs });
    const main = runtime.getSheet('Main_Filter');
    main.setCol(11, 'D', 'virtual/matrix/');
    main.setCol(14, 'D', 'virtual/compliance/');
    main.setCol(11, 'L', 'virtual/voyager/vt.xlsx');
    runUnitTypeValidation(runtime);

    const result = await exportSelectedWorkbook(runtime, { unitType: true }, {});
    expect(result.ok).toBe(true);
    if (!result.ok) {
      return;
    }
    const book = await loadOriginal(await result.blob.arrayBuffer(), new Map());
    expect(book.worksheets.map((s) => s.name)).toEqual(['Unit Type', 'AMI_UnitType_Mapping', 'Voyager_Report']);
    const sheet = book.getWorksheet('Unit Type')!;
    const merges = (sheet.model as { merges?: string[] }).merges ?? [];
    expect(merges).toContain('A5:C5');
    expect(merges).not.toContain('I5:N5');
    expect(merges).toContain('A1:B1');
    expect(sheet.getCell('A6').value).toBe('Source');
    expect(sheet.getCell('B6').value).toBe('Voyager');
    expect(sheet.getCell('C6').value).toBe('Match');
    const argb = (addr: string) => (sheet.getCell(addr).fill as { fgColor?: { argb?: string } }).fgColor?.argb;
    expect(argb('A5')).toBe('FF4E95D9');
    expect(argb('C6')).toBe('FFD9F2D0');
    expect(argb('A6')).toBe('FFDCEAF7');
    expect(argb('C7')).toBe('FFC6EFCE');
    expect(sheet.getCell('C7').value).toBe(true);
    expect(sheet.getCell('C2').value).toBe(1);
    expect(sheet.getCell('C5').border?.right?.style).toBe('medium');
  });

  it('copies the uploaded Voyager / AMI files exactly (values, formats, fonts, borders, merges)', async () => {
    const buildBuffer = async (fill: (wb: Workbook) => void): Promise<ArrayBuffer> => {
      const wb = createExportWorkbook();
      fill(wb);
      return (await wb.xlsx.writeBuffer()) as ArrayBuffer;
    };
    const plain = await buildBuffer((wb) => {
      const s = wb.addWorksheet('Sheet1');
      s.addRow([]);
      s.addRow(['Property Code', 'Property Name']);
      s.addRow(['abc', 'ABC Apartments']);
    });
    const compliance = await buildBuffer((wb) => {
      wb.addWorksheet('Property Control').getCell('B3').value = 'abc';
      const s = wb.addWorksheet('AMI & Unit Type Mapping');
      s.addRow(['Voyager Unit Type', 'Description', 'Bedroom Size', 'Bathroom Size', 'Square Footage']);
      s.addRow(['1BR', '1 Bed', 1, 1, 700]);
      const h = s.getCell('A1');
      h.font = { name: 'Aptos Narrow', size: 11, bold: true };
      h.border = { left: { style: 'thin' }, right: { style: 'thin' }, top: { style: 'thin' }, bottom: { style: 'thin' } };
      h.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFCFE2F3' } };
      h.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      s.getRow(1).height = 38;
      s.getColumn(1).width = 27;
      s.getCell('B2').numFmt = '@';
    });
    const voyager = await buildBuffer((wb) => {
      const s = wb.addWorksheet('Sheet1');
      s.addRow(['Unit Type Report']);
      s.addRow(['property=abc']);
      s.addRow([]);
      s.addRow(['Property', 'Unit Type', 'Description', 'Sqft', 'Rooms', 'Baths']);
      s.addRow(['abc', '1BR', '1 Bed', 700, 1, 1]);
      s.mergeCells('A1:C1');
      s.getCell('D5').numFmt = '$#,##0.00';
      s.getCell('D5').font = { name: 'Tahoma', size: 7 };
      s.getCell('E5').value = '550';
    });

    const fs = new BrowserFileSystemBridge();
    fs.registerWorkbook('virtual/matrix/pm.xlsx', WorkbookRuntime.loadExternalFromXlsxBuffer('virtual/matrix/pm.xlsx', plain));
    fs.registerWorkbook(
      'virtual/compliance/abc.xlsx',
      WorkbookRuntime.loadExternalFromXlsxBuffer('virtual/compliance/abc.xlsx', compliance),
    );
    fs.registerWorkbook('virtual/voyager/vt.xlsx', WorkbookRuntime.loadExternalFromXlsxBuffer('virtual/voyager/vt.xlsx', voyager));

    const runtime = WorkbookRuntime.fromSheetMap(loadSanitizedTemplate(), { fs });
    const main = runtime.getSheet('Main_Filter');
    main.setCol(11, 'D', 'virtual/matrix/');
    main.setCol(14, 'D', 'virtual/compliance/');
    main.setCol(11, 'L', 'virtual/voyager/vt.xlsx');
    runUnitTypeValidation(runtime);

    const result = await exportSelectedWorkbook(runtime, { unitType: true }, {});
    expect(result.ok).toBe(true);
    if (!result.ok) {
      return;
    }
    const book = await loadOriginal(await result.blob.arrayBuffer(), new Map());

    const v = book.getWorksheet('Voyager_Report')!;
    expect((v.model as { merges?: string[] }).merges).toContain('A1:C1');
    expect(v.getCell('D5').value).toBe(700); // still a number, not text
    expect(v.getCell('D5').numFmt).toBe('$#,##0.00');
    expect(v.getCell('D5').font?.name).toBe('Tahoma');
    expect(v.getCell('E5').value).toBe('550'); // text stays text

    const a = book.getWorksheet('AMI_UnitType_Mapping')!;
    expect(a.getCell('A1').font?.bold).toBe(true);
    expect(a.getCell('A1').font?.name).toBe('Aptos Narrow');
    expect(a.getCell('A1').border?.left?.style).toBe('thin');
    expect((a.getCell('A1').fill as { fgColor?: { argb?: string } }).fgColor?.argb).toBe('FFCFE2F3');
    expect(a.getCell('A1').alignment?.wrapText).toBe(true);
    expect(a.getRow(1).height).toBe(38);
    expect(a.getColumn(1).width).toBeCloseTo(27, 0);
    expect(a.getCell('B2').numFmt).toBe('@');
    expect(a.getCell('E2').value).toBe(700);
  });
});
