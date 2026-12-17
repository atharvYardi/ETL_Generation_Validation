import { describe, expect, it } from 'vitest';
import * as XLSX from 'xlsx';
import { EtlTable } from '../models/etl.models';
import { EtlSheetBuilder } from '../etl/etl-template';
import { assignLikeExcel } from '../etl/vba-helpers';
import { realPageTemplate } from '../etl/realpage/realpage-templates';
import { etlTableToSheet, writeWorkbook } from './xlsx-writer';

describe('leading zeros', () => {
  it('keeps a leading zero as text and still turns other numbers into numbers', () => {
    expect(assignLikeExcel('007', false)).toBe('007');
    expect(assignLikeExcel('02134', false)).toBe('02134');
    expect(assignLikeExcel('0123456789', false)).toBe('0123456789');
    expect(assignLikeExcel('0', false)).toBe(0);
    expect(assignLikeExcel('0.5', false)).toBe(0.5);
    expect(assignLikeExcel('12', false)).toBe(12);
  });

  it('keeps the zeros in a General ETL column (both sources)', () => {
    for (const out of [new EtlSheetBuilder('ETL_ResLeaseCharges'), new EtlSheetBuilder('ETL_ResLeaseCharges', realPageTemplate('ETL_ResLeaseCharges'))]) {
      out.startRow();
      out.setString('Charge_Code', '0012');
      expect(out.rows[0][out.col('Charge_Code')]).toBe('0012');
    }
  });
});

describe('dates in the exported workbook', () => {
  const table = (): EtlTable => {
    const out = new EtlSheetBuilder('ETL_ResTenants', realPageTemplate('ETL_ResTenants'));
    out.startRow();
    out.setString('Move_In_Date', '3/31/2017'); // a Text column in the template
    out.setString('Lease_From_Date', '2/1/2025'); // a Text column in the template
    out.setString('Move_Out_Date', 'not a date');
    out.setString('Zipcode', '02134');
    return out.build();
  };

  it('writes date columns as real dates with the built-in date format, also where the template says Text', () => {
    const sheet = etlTableToSheet(table());
    const wb = XLSX.read(writeWorkbook([sheet]), { type: 'array', cellDates: false, cellNF: true });
    const ws = wb.Sheets[wb.SheetNames[0]];
    const headers = table().headers;
    const at = (h: string) => ws[XLSX.utils.encode_cell({ r: 2, c: headers.indexOf(h) })];
    expect(at('Move_In_Date').t).toBe('n');
    expect(at('Move_In_Date').z).toBe('m/d/yyyy'); // always 6/12/2008, not dash separated
    expect(at('Lease_From_Date').t).toBe('n');
    expect(at('Move_Out_Date').v).toBe('not a date'); // not a date: left as it is
    expect(at('Zipcode').v).toBe('02134'); // leading zero kept
  });
});
