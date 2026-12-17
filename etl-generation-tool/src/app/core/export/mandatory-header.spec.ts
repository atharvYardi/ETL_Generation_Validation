import { describe, expect, it } from 'vitest';
import * as XLSX from 'xlsx-js-style';
import { ETL_MANDATORY, MANDATORY_FILL_RGB } from '../etl/etl-mandatory.generated';
import { EtlSheetBuilder } from '../etl/etl-template';
import { realPageTemplate } from '../etl/realpage/realpage-templates';
import { EtlTable } from '../models/etl.models';
import { blankTable } from '../templates/template-catalog';
import { BundleEntry, verifyWorkbook } from './bundle';
import { etlTableToSheet, mandatoryHeaders, writeWorkbook } from './xlsx-writer';

const read = (buf: ArrayBuffer) => {
  const wb = XLSX.read(buf, { type: 'array', cellStyles: true, cellNF: true, sheetStubs: true });
  return wb.Sheets[wb.SheetNames[0]];
};
const fillOf = (ws: XLSX.WorkSheet, r: number, c: number): string | undefined => {
  const s = ws[XLSX.utils.encode_cell({ r, c })]?.s as { fgColor?: { rgb?: string }; patternType?: string } | undefined;
  return s?.patternType === 'solid' ? s.fgColor?.rgb : undefined;
};

const tenants = (source: 'mri-boston-post' | 'realpage'): EtlTable => {
  const out = new EtlSheetBuilder('ETL_ResTenants', source === 'realpage' ? realPageTemplate('ETL_ResTenants') : undefined);
  out.startRow('P1');
  out.setString('Property_Code', 'P1');
  out.setString('First_Name', 'Ann');
  return out.build();
};

describe('mandatory column headers', () => {
  it('has the macro workbooks highlight colour (Accent 6, lighter 40%)', () => {
    expect(MANDATORY_FILL_RGB).toBe('8ED973');
    expect(Object.keys(ETL_MANDATORY)).toEqual(['mri-boston-post', 'realpage']);
  });

  it('fills exactly the mandatory header cells of the sheet and nothing else', () => {
    const t = tenants('mri-boston-post');
    const ws = read(writeWorkbook([etlTableToSheet(t, 'Sheet1', { source: 'mri-boston-post' })]));
    const must = mandatoryHeaders('mri-boston-post', 'ETL_ResTenants');
    expect(must.size).toBeGreaterThan(10);
    t.headers.forEach((h, c) => {
      const fill = fillOf(ws, 1, c);
      if (must.has(h)) expect(fill, h).toMatch(/8ED973$/i);
      else expect(fill, h).toBeUndefined();
    });
    expect(fillOf(ws, 0, 0)).toBeUndefined(); // title row
    expect(fillOf(ws, 2, 0)).toBeUndefined(); // data row
  });

  it('follows the ETL Source: the RealPage workbook marks other columns (e.g. Tenant_Code is optional there)', () => {
    expect(mandatoryHeaders('mri-boston-post', 'ETL_ResTenants').has('Tenant_Code')).toBe(true);
    expect(mandatoryHeaders('realpage', 'ETL_ResTenants').has('Tenant_Code')).toBe(false);
    const ws = read(writeWorkbook([etlTableToSheet(tenants('realpage'), 'Sheet1', { source: 'realpage' })]));
    const c = tenants('realpage').headers.indexOf('Tenant_Code');
    expect(fillOf(ws, 1, c)).toBeUndefined();
  });

  it('leaves the data and the layout alone when no blank row is asked for', () => {
    const t = tenants('mri-boston-post');
    const s = etlTableToSheet(t);
    expect(s.aoa.length).toBe(3);
    expect(s.aoa[2]).toEqual(t.rows[0]);
  });
});

describe('empty row at the end', () => {
  it('keeps title, headers and data in their rows and adds one empty row after the last data row', () => {
    const t = tenants('mri-boston-post');
    const s = etlTableToSheet(t, 'Sheet1', { blankRow: true });
    expect(s.aoa.length).toBe(4);
    expect(s.aoa[1]).toEqual(t.headers);
    expect(s.aoa[2]).toEqual(t.rows[0]); // data stays in row 3
    expect(s.aoa[3].length).toBe(t.headers.length);
    expect(s.aoa[3].every((v) => v === null)).toBe(true);

    const buf = writeWorkbook([s]);
    const ws = read(buf);
    const pc = t.headers.indexOf('Property_Code');
    const fn = t.headers.indexOf('First_Name');
    expect(ws[XLSX.utils.encode_cell({ r: 2, c: pc })].v).toBe('P1');
    expect(ws[XLSX.utils.encode_cell({ r: 2, c: fn })].v).toBe('Ann');
    for (let c = 0; c < t.headers.length; c++) expect(ws[XLSX.utils.encode_cell({ r: 3, c })]?.v ?? null).toBeNull();
    expect(XLSX.utils.decode_range(ws['!ref']!).e.r).toBe(3);

    // the exporter's own check (rows written = rows planned) still passes
    const entry: BundleEntry = { path: 'P1/ETL_ResTenants.xlsx', property: 'P1', module: 'Resident', sheets: [s], rows: 1 };
    expect(verifyWorkbook(buf, entry)).toBeNull();
  });

  it('keeps the column structure: same headers, same column count, no extra cells in the empty row', () => {
    const t = tenants('mri-boston-post');
    const plain = etlTableToSheet(t);
    const withBlank = etlTableToSheet(t, 'Sheet1', { blankRow: true });
    expect(withBlank.aoa[1]).toEqual(plain.aoa[1]);
    expect(withBlank.aoa[0]).toEqual(plain.aoa[0]);
    expect(withBlank.aoa.slice(2, -1)).toEqual(plain.aoa.slice(2));
  });

  it('a blank template (no data rows) still lists the empty row and the highlighted headers', () => {
    const t = blankTable('ETL_AffUnits');
    const buf = writeWorkbook([etlTableToSheet(t, undefined, { blankRow: true })]);
    const ws = read(buf);
    expect(XLSX.utils.decode_range(ws['!ref']!).e.r).toBe(2);
    expect(fillOf(ws, 1, t.headers.indexOf('Property_Code'))).toMatch(/8ED973$/i);
  });
});
