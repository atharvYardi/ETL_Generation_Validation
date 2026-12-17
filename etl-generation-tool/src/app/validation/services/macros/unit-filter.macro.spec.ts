import { describe, expect, it } from 'vitest';
import { vbaIsNumeric, vbaToNumber } from '../../utils/excel-common';
import { WorksheetAdapter } from '../../utils/worksheet-adapter';
import { REALPAGE_MODULE_SHEET_LAYOUTS } from '../../utils/module-sheet-layouts';
import { addValidationSheet, createExportWorkbook, loadOriginal, toArgbHex } from '../../utils/excel-export';
import { WorkbookRuntime } from '../workbook-runtime';
import { MemoryFileSystemBridge } from '../test-memory-fs';
import {
  cleanAddressPart,
  cleanUnitCode,
  compareUnitSourceVsVoyager,
  findHeaderColumnContains,
  getNumericPartUnit,
  pullUnitDataFromFilterFile,
} from './unit-filter.macro';

describe('unit-filter helpers', () => {
  it('cleanUnitCode normalises spaces and symbols', () => {
    expect(cleanUnitCode(' 101 A ')).toBe('101-A');
    expect(cleanUnitCode('12/B#')).toBe('12B');
    expect(cleanUnitCode('--7--8--')).toBe('7-8');
  });

  it('cleanAddressPart trims trailing punctuation and double spaces', () => {
    expect(cleanAddressPart('25325  Grodan Dr #,')).toBe('25325 Grodan Dr');
    expect(cleanAddressPart('  1 Main St. ')).toBe('1 Main St');
  });

  it('getNumericPartUnit returns integers, decimals or empty', () => {
    expect(getNumericPartUnit('1,257')).toBe(1257);
    expect(getNumericPartUnit('12.5')).toBe(12.5);
    expect(getNumericPartUnit('n/a')).toBe('');
    expect(getNumericPartUnit('')).toBe('');
  });

  it('findHeaderColumnContains finds a header by partial text', () => {
    const ws = WorksheetAdapter.fromMatrix('S', [['Unit Code', 'Market Unit Rent'], ['101', '1257']]);
    expect(findHeaderColumnContains(ws, 'market unit rent')).toBe(2);
    expect(findHeaderColumnContains(ws, 'nothing')).toBe(0);
  });

  it('compareUnitSourceVsVoyager marks matches and totals', () => {
    const ws = WorksheetAdapter.fromMatrix('Unit', [[], [], [], [], [], []]);
    const src = ['101', 1, 'A', 'T1', 1000, 500, 1, 1];
    const voy = ['101', 1, 'A', 'T1', 1000, 500, 1, 2];
    src.forEach((v, i) => ws.set(7, 13 + i, v));
    voy.forEach((v, i) => ws.set(7, 22 + i, v));
    compareUnitSourceVsVoyager(ws);
    expect(ws.get(7, 2)).toBe(true);
    expect(ws.get(7, 9)).toBe(false); // Bath differs
    expect(ws.get(7, 10)).toBe('NO');
  });
});

describe('Unit export colours', () => {
  it('writes real green/red fills (not black) for the macro rgb() colours', async () => {
    const ws = WorksheetAdapter.fromMatrix('Unit', [[], [], [], [], [], []]);
    ['101', 1, 'A', 'T1', 1000, 500, 1, 1].forEach((v, i) => ws.set(7, 13 + i, v));
    ['101', 1, 'A', 'T1', 1000, 500, 1, 2].forEach((v, i) => ws.set(7, 22 + i, v));
    compareUnitSourceVsVoyager(ws);
    const layout = REALPAGE_MODULE_SHEET_LAYOUTS.find((l) => l.moduleId === 'unit')!;
    const out = createExportWorkbook();
    addValidationSheet(out, 'Unit', ws, layout);
    const book = await loadOriginal((await out.xlsx.writeBuffer()) as ArrayBuffer, new Map());
    const sheet = book.getWorksheet('Unit')!;
    const argb = (addr: string) => (sheet.getCell(addr).fill as { fgColor?: { argb?: string } }).fgColor?.argb;
    expect(argb('B7')).toBe('FFC6EFCE');
    expect(argb('I7')).toBe('FFFFC7CE');
    expect(argb('J7')).toBe('FFFFC7CE');
    expect(toArgbHex('rgb(198, 239, 206)')).toBe('C6EFCE');
    expect(toArgbHex('#ffc7ce')).toBe('FFC7CE');
  });
});

describe('currency text (VBA IsNumeric)', () => {
  it('reads $ and thousands separators like Excel', () => {
    expect(vbaIsNumeric('$1,257.00')).toBe(true);
    expect(vbaToNumber('$1,257.00')).toBe(1257);
    expect(vbaToNumber('($12.50)')).toBe(-12.5);
    expect(vbaIsNumeric('abc')).toBe(false);
    expect(getNumericPartUnit('$1,257')).toBe(1257);
  });
});

describe('Unit validation with Voyager rent formatted as currency', () => {
  it('imports Voyager Rent and matches it with the compliance Market Unit Rent', async () => {
    const fs = new MemoryFileSystemBridge();
    fs.register({
      filePath: 'virtual/voyager/unit.xlsx',
      sheets: {
        Sheet1: [
          ['Unit Directory'],
          [],
          ['Property = Woodridge Apartments'],
          [],
          ['Unit', 'Address', null, 'Unit Type', 'Rent', null, 'Deposit', 'Sqft', 'Room', 'Baths', 'Notes'],
          ['101     ', '25325 Grodan Dr #101', null, '753_1BD ', '$1,257.00', null, null, '550', '1', null, ''],
        ],
      },
    });
    fs.register({
      filePath: 'virtual/compliance/c.xlsx',
      sheets: {
        'AMI & Unit Type Mapping': [
          ['Unit Code', 'Voyager Building ID', 'Unit Address with City, State, and ZIP', 'Bedroom Size', 'Bathroom Size', 'Unit Square Footage', 'Voyager Unit Type', 'Market Unit Rent'],
          ['101', '1', '25325 Grodan Dr #101, Southfield, MI 48033', '1', '1', '550', '753_1BD', '1257'],
        ],
      },
    });
    const unit = WorksheetAdapter.fromMatrix('Unit', [[], [], [], [], [], []]);
    const filter = WorksheetAdapter.fromMatrix('Filter', []);
    const rt = WorkbookRuntime.fromSheetMap({ Filter: filter, Unit: unit }, { fs });
    filter.setCol(8, 'L', 'virtual/voyager/unit.xlsx');
    filter.setCol(8, 'D', 'virtual/compliance/c.xlsx');

    await pullUnitDataFromFilterFile(rt);

    expect(unit.getCol(7, 'Z')).toBe(1257); // Voyager Rent
    expect(unit.getCol(7, 'Q')).toBe(1257); // Source Rent
    expect(unit.getCol(7, 'F')).toBe(true); // Rent matches
  });
});
