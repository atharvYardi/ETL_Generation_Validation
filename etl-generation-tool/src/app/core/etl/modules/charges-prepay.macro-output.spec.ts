import { existsSync, readFileSync } from 'node:fs';
import * as XLSX from 'xlsx';
import { describe, expect, it } from 'vitest';
import { CoaLite } from '../../models/etl.models';
import { cleanNumber } from '../excel-dates';
import { runModule } from '../etl-engine';
import { parseAmountValue } from './charges-prepay.etl';

/**
 * The ETL_FinCharges / ETL_FinPrePayments sheets that the macro (ChgPrepay.bas) left in "Aff Implementation Tool - MRI Boston Post.xlsm"
 * are the reference: the same aged-receivable report, COA Mapping and Go Live Date must give the same two ETLs here.
 * Skipped when the sample files are not on this PC.
 */
const BASE = 'C:/OneDrive/OneDrive - Yardi Systems, Inc/Implementation';
const XLSM = `${BASE}/Angular Validation tool/ETL Tool/Aff Implementation Tool - MRI Boston Post.xlsm`;
const AR = `${BASE}/Lockwood/Validation/Boston Post/AR/b09_country club apartments_aged receivable.xls`;
const sample = existsSync(XLSM) && existsSync(AR);

const aoaOf = (wb: XLSX.WorkBook, name: string): unknown[][] => XLSX.utils.sheet_to_json<unknown[]>(wb.Sheets[name], { header: 1, defval: '', raw: true }) as unknown[][];

describe('brackets are negative amounts (macro IsStringAmount / ParseAmount)', () => {
  it('(100) -> -100 and (250.75) -> -250.75, in every text form', () => {
    expect(parseAmountValue('(100)')).toBe(-100);
    expect(parseAmountValue('(250.75)')).toBe(-250.75);
    expect(parseAmountValue('(1,234.50)')).toBe(-1234.5);
    expect(parseAmountValue(' ( 100 ) ')).toBe(-100);
    expect(parseAmountValue('$(100.00)')).toBe(-100);
    expect(parseAmountValue('(100')).toBe(-100); // the macro looks for the opening bracket
    expect(parseAmountValue('100)')).toBe(100);
    expect(parseAmountValue('100.5')).toBe(100.5);
    expect(parseAmountValue('-100')).toBe(-100);
    expect(parseAmountValue('100-')).toBe(-100);
    expect(parseAmountValue('1-2')).toBe(0); // IsNumeric is False
    expect(parseAmountValue('n/a')).toBe(0);
    expect(parseAmountValue(-100)).toBe(-100);
  });
});

describe.skipIf(!sample)('Charges & Prepayments: Angular output = macro output', () => {
  it('gives the same two ETLs (rows, PERSON, OFFSET, AMOUNT, dates, notes) as the macro workbook', () => {
    const wb = XLSX.read(readFileSync(XLSM), { type: 'buffer' });
    const coa: CoaLite[] = aoaOf(wb, 'COA Mapping')
      .slice(2)
      .filter((r) => String(r[1]).trim() !== '')
      .map((r) => ({ source: String(r[1]), voyager: String(r[2]), description: '', subsidy: String(r[3]), suspense: String(r[4]) }));
    const goLive = aoaOf(wb, 'ChgPrepay')[15][2] as number; // C16
    const goLiveIso = new Date(Date.UTC(1899, 11, 30) + goLive * 86_400_000).toISOString().slice(0, 10);

    const buf = readFileSync(AR);
    const file = { name: AR.split('/').pop()!, buffer: buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength) as ArrayBuffer, role: 'aging' };
    const r = runModule('charges-prepayments', [file], undefined, { values: { goLiveDate: goLiveIso }, coa });
    expect(r.tables.map((t) => t.sheet)).toEqual(['ETL_FinCharges', 'ETL_FinPrePayments']); // two ETLs

    const serial = (v: unknown): unknown => (v instanceof Date ? Math.round(v.getTime() / 86_400_000) + 25569 : v);
    const compare = (sheet: 'ETL_FinCharges' | 'ETL_FinPrePayments', headers: string[]) => {
      const t = r.tables.find((x) => x.sheet === sheet)!;
      const macro = aoaOf(wb, sheet);
      const macroHeaders = macro[1].map(String);
      const macroRows = macro.slice(2).filter((row) => row.some((v) => v !== ''));
      expect(t.rows.length, `${sheet} row count`).toBe(macroRows.length);
      expect(macroRows.length).toBeGreaterThan(0);
      const diffs: string[] = [];
      t.rows.forEach((row, i) => {
        for (const h of headers) {
          let a = serial(row[t.headers.indexOf(h)]);
          let m = macroRows[i][macroHeaders.indexOf(h)];
          if (typeof a === 'number') a = cleanNumber(a);
          if (typeof m === 'number') m = cleanNumber(m);
          if (String(a ?? '') !== String(m ?? '')) diffs.push(`${sheet} row ${i + 1} ${h}: ${String(a)} vs macro ${String(m)}`);
        }
      });
      expect(diffs).toEqual([]);
    };
    compare('ETL_FinCharges', ['TRANNUM', 'PROPERTY', 'PERSON', 'OFFSET', 'AMOUNT', 'DATE', 'POSTMONTH', 'NOTES', 'REF']);
    compare('ETL_FinPrePayments', ['Id', 'Property_Code', 'Date', 'Amount', 'POSTMONTH', 'Ext_Ref_Person_Id', 'Notes', 'CheckNumber', 'IsAutoApply']);
  });

  it('a COA that marks every Receivable Type Yes / No leaves ETL_FinCharges empty, as the macro does', () => {
    const coa: CoaLite[] = ['Unapplied Payment', 'Rent', 'Late Charge', 'NSF Charge', 'Security Deposit', 'Unapplied Deposit'].map((source) => ({ source, voyager: 'x', description: '', subsidy: '', suspense: 'No' }));
    const buf = readFileSync(AR);
    const file = { name: AR.split('/').pop()!, buffer: buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength) as ArrayBuffer, role: 'aging' };
    const r = runModule('charges-prepayments', [file], undefined, { values: { goLiveDate: '2026-12-08' }, coa });
    const [ch, pp] = r.tables;
    expect(ch.rows).toHaveLength(0);
    expect(pp.rows.length).toBe(46);
    expect(r.log.some((l) => l.includes('ETL_FinCharges is empty'))).toBe(true);
  });
});
