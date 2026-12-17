import { describe, expect, it } from 'vitest';
import { existsSync, readFileSync, readdirSync, writeFileSync } from 'node:fs';
import * as XLSX from 'xlsx';
import { EtlTable, InputFile } from '../models/etl.models';
import { runModule, scanFiles } from '../etl/etl-engine';
import { buildBundle, verifyWorkbook } from './bundle';
import { writeWorkbook } from './xlsx-writer';
import { EXPORT_ROOT, planExport, summarizeByProperty } from './export-plan';
import { UNASSIGNED, filterTableRows, folderNameOf, splitByProperty } from './property-groups';
import { createZip, crc32, listZip } from './zip-store';

const table = (rows: (string | number)[][], extra: Partial<EtlTable> = {}): EtlTable => ({
  sheet: 'ETL_Test',
  title: 'ETL_Test',
  headers: ['Property_Code', 'Name'],
  rows,
  ...extra,
});

describe('property grouping', () => {
  it('splits by Property_Code, case-insensitively, keeping order', () => {
    const parts = splitByProperty(table([['CTBRK', 'a'], ['woOLN', 'b'], ['ctbrk', 'c'], ['', 'd']]));
    expect(parts.map((p) => p.code)).toEqual(['CTBRK', 'woOLN', UNASSIGNED]);
    expect(parts[0].table.rows.map((r) => r[1])).toEqual(['a', 'c']);
  });

  it('uses the owners of a sheet without a Property_Code column', () => {
    const t: EtlTable = { sheet: 'S', title: 'S', headers: ['A'], rows: [[1], [2], [3]], owners: ['p1', 'p2', 'p1'] };
    const parts = splitByProperty(t);
    expect(parts.map((p) => [p.code, p.table.rows.length])).toEqual([['p1', 2], ['p2', 1]]);
  });

  it('keeps owners in step when rows are filtered', () => {
    const t: EtlTable = { sheet: 'S', title: 'S', headers: ['A'], rows: [[1], [2], [3]], owners: ['p1', 'p2', 'p1'] };
    const f = filterTableRows(t, (i) => i !== 0);
    expect(f.owners).toEqual(['p2', 'p1']);
  });

  it('makes safe folder names', () => {
    expect(folderNameOf('a/b:c*')).toBe('a_b_c_');
    expect(folderNameOf('  ')).toBe(UNASSIGNED);
    expect(folderNameOf('x. ')).toBe('x');
  });
});

describe('zip writer', () => {
  it('round-trips names, sizes and CRCs', () => {
    const files = [
      { path: 'ETL_Export/b09/a.xlsx', data: new Uint8Array([1, 2, 3, 4]) },
      { path: 'ETL_Export/b51/ü.xlsx', data: new Uint8Array(70000).map((_, i) => i % 251) },
    ];
    const zip = createZip(files);
    const list = listZip(zip);
    expect(list.map((e) => e.path)).toEqual(files.map((f) => f.path));
    expect(list.map((e) => e.size)).toEqual([4, 70000]);
    expect(list[0].crc).toBe(crc32(files[0].data));
  });

  it('CRC-32 of "123456789" is the standard check value', () => {
    expect(crc32(new TextEncoder().encode('123456789'))).toBe(0xcbf43926);
  });
});

describe('export plan and bundle', () => {
  const sources = [
    { id: 'unit' as const, title: 'Unit', outputFiles: ['ETL_All_CommUnits'], tables: [table([['CTBRK', 'u1'], ['WOOLN', 'u2'], ['CTBRK', 'u3']])] },
    { id: 'building' as const, title: 'Building', outputFiles: ['ETL_All_Aff_Building'], tables: [table([['CTBRK', 'b1'], ['GONIC', 'b2']])] },
    { id: 'results-reasons' as const, title: 'Reasons', outputFiles: ['ETL_All_ResCancelReasons'], tables: [table([])] },
  ];

  it('lays out ETL_Export/<property>/<file>.xlsx, one file per property and ETL, skipping empty sheets', () => {
    const plan = planExport(sources);
    expect(plan.entries.map((e) => e.path)).toEqual([
      `${EXPORT_ROOT}/CTBRK/ETL_All_CommUnits.xlsx`,
      `${EXPORT_ROOT}/WOOLN/ETL_All_CommUnits.xlsx`,
      `${EXPORT_ROOT}/CTBRK/ETL_All_Aff_Building.xlsx`,
      `${EXPORT_ROOT}/GONIC/ETL_All_Aff_Building.xlsx`,
    ]);
    expect(plan.empty).toEqual([{ module: 'Reasons', sheet: 'ETL_Test' }]);
    expect(plan.entries.reduce((n, e) => n + e.rows, 0)).toBe(5);
  });

  it('summarises ETL files and rows per property', () => {
    const s = summarizeByProperty(sources);
    expect(s.map((x) => [x.code, x.files.length, x.rows])).toEqual([['CTBRK', 2, 3], ['GONIC', 1, 1], ['WOOLN', 1, 1]]);
  });

  it('writes, verifies and zips every file; the ZIP holds exactly the planned files', () => {
    const plan = planExport(sources);
    const r = buildBundle(plan.entries, 'both');
    expect(r.report.every((x) => x.verified)).toBe(true);
    expect(r.files).toHaveLength(plan.entries.length);
    const list = listZip(new Uint8Array(r.zip!));
    expect(list.map((e) => e.path)).toEqual(plan.entries.map((e) => e.path));
    // each file is a real workbook with the right rows
    const wb = XLSX.read(r.files[0].buffer, { type: 'array' });
    // title + headers + 2 data rows + one empty row at the end
    expect(XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { header: 1 })).toHaveLength(2 + 2 + 1);
  });

  it('files-only and zip-only modes return what they promise', () => {
    const plan = planExport(sources);
    expect(buildBundle(plan.entries, 'files').zip).toBeNull();
    const z = buildBundle(plan.entries, 'zip');
    expect(z.files).toHaveLength(0);
    expect(z.zip).not.toBeNull();
  });

  it('verification catches a workbook that lost rows or is damaged', () => {
    const entry = planExport(sources).entries[0];
    const fewer = writeWorkbook([{ ...entry.sheets[0], aoa: entry.sheets[0].aoa.slice(0, -1) }]);
    expect(verifyWorkbook(fewer, entry)).toContain('expected');
    expect(verifyWorkbook(new ArrayBuffer(0), entry)).toContain('empty');
    expect(verifyWorkbook(new Uint8Array([1, 2, 3, 4, 5]).buffer, entry)).not.toBeNull();
    expect(verifyWorkbook(writeWorkbook(entry.sheets), entry)).toBeNull();
  });
});

const BASE = 'C:/OneDrive/OneDrive - Yardi Systems, Inc/Implementation/Lockwood/Validation/Boston Post';
const present = existsSync(`${BASE}/Matrix`) && existsSync(`${BASE}/Compliance`);

function load(dir: string, role: string): InputFile[] {
  return readdirSync(`${BASE}/${dir}`)
    .filter((n) => /\.xls/i.test(n) && !n.startsWith('~$'))
    .map((n) => {
      const b = readFileSync(`${BASE}/${dir}/${n}`);
      return { name: n, buffer: b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength) as ArrayBuffer, role, key: `${n}|${b.length}` };
    });
}

describe.skipIf(!present)('multi-property run on the Boston Post files', () => {
  const matrix = load('Matrix', 'matrix');
  const compliance = load('Compliance', 'compliance');

  it('scan groups the two Compliance Workbooks by property code', () => {
    const entries = scanFiles([...matrix, ...compliance]);
    const comp = entries.filter((e) => e.role === 'compliance');
    expect(comp.length).toBe(compliance.length);
    expect(new Set(comp.map((e) => e.property))).toEqual(new Set(['b09', 'b51']));
    expect(entries.find((e) => e.role === 'matrix')?.properties).toBeGreaterThan(100);
  });

  it('every ETL of both properties exports into its own property folder, nothing skipped', () => {
    const inputs = [...compliance, ...matrix];
    const ids = ['property', 'building', 'unit-type', 'unit-type-charges', 'unit', 'property-sources', 'results-reasons'] as const;
    const defs: Record<string, string[]> = {
      property: ['ETL_All_CommProp'],
      building: ['ETL_All_Aff_Building'],
      'unit-type': ['ETL_All_ResUnitTypes'],
      'unit-type-charges': ['ETL_All_ResUnitTypeDetails'],
      unit: ['ETL_All_CommUnits'],
      'property-sources': ['ETL_All_ResSourceNames'],
      'results-reasons': ['ETL_All_ResCancelReasons'],
    };
    const sources = ids.map((id) => ({ id, title: id, outputFiles: defs[id], tables: runModule(id, inputs).tables }));
    const plan = planExport(sources);
    const props = new Set(plan.entries.map((e) => e.property));
    expect(props).toEqual(new Set(['b09', 'b51']));
    // every non-empty table must produce a file for each of the properties it has rows for
    const expectedFiles = sources.reduce((n, s) => n + s.tables.reduce((m, t) => m + splitByProperty(t).length, 0), 0);
    expect(plan.entries).toHaveLength(expectedFiles);
    expect(plan.entries.every((e) => !e.path.includes('/0/'))).toBe(true);
    // each ETL's rows are fully accounted for across the property files
    const rowsOut = plan.entries.reduce((n, e) => n + e.rows, 0);
    const rowsIn = sources.reduce((n, s) => n + s.tables.reduce((m, t) => m + t.rows.length, 0), 0);
    expect(rowsOut).toBe(rowsIn);

    const r = buildBundle(plan.entries, 'zip');
    expect(r.report.filter((x) => !x.verified)).toEqual([]);
    const names = listZip(new Uint8Array(r.zip!)).map((e) => e.path);
    expect(names).toHaveLength(plan.entries.length);
    console.log('ZIP', names.length, 'files', names.slice(0, 20));
    if (process.env['ETL_ZIP_OUT']) writeFileSync(process.env['ETL_ZIP_OUT'], new Uint8Array(r.zip!));
  });
});
