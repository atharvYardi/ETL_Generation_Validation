import { describe, expect, it } from 'vitest';
import * as XLSX from 'xlsx';
import { runModule, isWorkbookName } from './etl-engine';
import { etlTableToSheet, writeWorkbook } from '../export/xlsx-writer';

function xlsxBuffer(sheets: Record<string, unknown[][]>): ArrayBuffer {
  const wb = XLSX.utils.book_new();
  for (const [n, a] of Object.entries(sheets)) XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(a as never[][]), n);
  return XLSX.write(wb, { bookType: 'xlsx', type: 'array' }) as ArrayBuffer;
}

describe('engine end to end (real .xlsx buffers)', () => {
  it('Dir(*.xls*) semantics: skips temp and non-Excel files, alphabetical order', () => {
    expect(isWorkbookName('a.xlsx')).toBe(true);
    expect(isWorkbookName('a.XLSM')).toBe(true);
    expect(isWorkbookName('a.xls')).toBe(true);
    expect(isWorkbookName('~$a.xlsx')).toBe(false);
    expect(isWorkbookName('a.csv')).toBe(false);
  });

  it('runs the Sources module, validates, and round-trips through the xlsx writer', () => {
    const mk = (code: string, names: string[]) =>
      xlsxBuffer({ 'Property Control': [['', ''], ['', ''], ['Property Code', code]], Sources: [['Source'], ...names.map((n) => [n])] });
    const progress: string[] = [];
    const res = runModule(
      'property-sources',
      [
        { name: 'b.xlsx', buffer: mk('P2', ['Flyer']) },
        { name: 'a.xlsx', buffer: mk('P1', ['Web', 'Referral']) },
        { name: '~$a.xlsx', buffer: new ArrayBuffer(1) },
        { name: 'notes.txt', buffer: new ArrayBuffer(1) },
      ],
      (p) => progress.push(p.message),
    );
    expect(res.tables[0].rows.map((r) => [r[0], r[2]])).toEqual([['P1', 'Web'], ['P1', 'Referral'], ['P2', 'Flyer']]);
    expect(res.issues).toEqual([]);
    expect(progress[0]).toBe('Reading a.xlsx');

    const out = writeWorkbook([{ name: 'Sheet1', aoa: etlTableToSheet(res.tables[0]).aoa }]);
    const back = XLSX.read(out, { type: 'array' });
    const aoa = XLSX.utils.sheet_to_json<unknown[]>(back.Sheets['Sheet1'], { header: 1, defval: null });
    expect(aoa[0][0]).toBe('ResSourceNames');
    expect(aoa[1]).toEqual(['Property_Code', 'Ref_Property_ID', 'Source_Name', 'Date_Inactive']);
    expect(aoa[2][0]).toBe('P1');
    expect(aoa[2][2]).toBe('Web');
  });

  it('handles 100,000+ rows quickly (Property Matrix)', () => {
    const header = ['Property Code', 'Property Name', 'Property Address 1', 'Property City', 'Property State', 'Property ZIP', 'Section 236', 'HOME'];
    const rows: unknown[][] = [header];
    for (let i = 0; i < 120_000; i++) rows.push([`p${i}`, `Name ${i}`, `${i} Main St`, 'Boston', 'Massachusetts', 2100 + (i % 500), i % 3 === 0 ? 'Y' : '', i % 5 === 0 ? 'Y' : '']);
    const buffer = xlsxBuffer({ Matrix: rows });
    const t0 = performance.now();
    const res = runModule('property', [{ name: 'big.xlsx', buffer }]);
    const ms = performance.now() - t0;
    expect(res.tables[0].rows.length).toBe(120_000);
    expect(res.issues.length).toBe(0);
    console.log(`120,000 property rows (parse + transform + validate): ${Math.round(ms)} ms`);
    expect(ms).toBeLessThan(60_000);
  }, 120_000);
});
