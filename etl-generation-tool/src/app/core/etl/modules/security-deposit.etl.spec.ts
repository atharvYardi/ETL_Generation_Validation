import { describe, expect, it } from 'vitest';
import { existsSync, readFileSync } from 'node:fs';
import { InputFile } from '../../models/etl.models';
import { runModule } from '../etl-engine';
import { SourceBook } from '../source-book';
import { buildFinDeposits, chargeCodeFor, cleanUnitCodeSD, parseGoLive, tenantKey } from './security-deposit.etl';

const COA = [
  { source: 'Security Deposit', voyager: '1200', description: 'Security Deposits Held' },
  { source: 'Pet Deposit', voyager: '', description: 'Pet' },
  { source: 'x', voyager: '1300', description: 'Key Deposit' },
];

describe('Security Deposit helpers', () => {
  it('cleans unit codes like CleanUnitCodeSD', () => {
    expect(cleanUnitCodeSD(' 12 B ')).toBe('12-B');
    expect(cleanUnitCodeSD('A#1/2')).toBe('A12');
    expect(cleanUnitCodeSD('--4--5--')).toBe('4-5');
  });

  it('builds the tenant key: unit + last + first, dropping a trailing middle initial', () => {
    expect(tenantKey('1', 'Hernandez Ramirez, Librada')).toBe('1Hernandez RamirezLibrada');
    expect(tenantKey('2', 'Smith, John Q')).toBe('2SmithJohn');
    expect(tenantKey('2', 'Smith, John Q.')).toBe('2SmithJohn');
    expect(tenantKey('3', 'Cher')).toBe('3Cher');
  });

  it('looks charge codes up by source name, then by Voyager name (case-insensitive, whole cell)', () => {
    expect(chargeCodeFor('security deposit', COA)).toBe('1200');
    expect(chargeCodeFor('KEY DEPOSIT', COA)).toBe('1300');
    expect(chargeCodeFor('Pet Deposit', COA)).toBe('');
    expect(chargeCodeFor('Other', COA)).toBeNull();
  });

  it('parses the Go Live Date', () => {
    expect(parseGoLive('2026-11-01')?.toISOString().slice(0, 10)).toBe('2026-11-01');
    expect(parseGoLive('11/1/2026')?.toISOString().slice(0, 10)).toBe('2026-11-01');
    expect(parseGoLive('')).toBeNull();
    expect(parseGoLive('2026-13-40')).toBeNull();
  });
});

describe('Security Deposit generation', () => {
  const report = (name: string) =>
    SourceBook.fromAoas(name, {
      Sheet1: [
        ['Deposits On Hand Report'],
        [],
        ['Active', '', 'Person Name', 'Indate', 'Apt\nNbr', 'Deposit Type', 'Balance\nOn Hand'],
        ['P', '', 'Smith, John Q', new Date(Date.UTC(2020, 0, 5)), '12 B', 'Security Deposit', 500],
        ['', '', '', '', '', '', ''],
        ['P', '', 'Doe, Jane', new Date(Date.UTC(2021, 2, 1)), '3', 'Pet Deposit', 200],
        ['P', '', 'Roe, Rich', new Date(Date.UTC(2021, 2, 1)), '4', 'Unapplied Deposit', 75],
        ['P', '', 'Zero, Zed', new Date(Date.UTC(2021, 2, 1)), '5', 'Security Deposit', 0],
        ['', '', 'Person Name', '', 'Apt\nNbr', 'Deposit Type', 'Balance\nOn Hand'],
        ['', '', 'Total', '', '', '# Deposits: 3', 775],
      ],
    });

  it('writes one row per included deposit with the macro layout', () => {
    const r = buildFinDeposits([report('b09 sample_depositsonhand.xls')], {
      lookup: null,
      options: { values: { goLiveDate: '2026-01-15', excludedTypes: 'unapplied deposit' }, coa: COA },
    });
    const t = r.tables[0];
    const c = (h: string) => t.headers.indexOf(h);
    expect(t.rows).toHaveLength(1); // Pet has no code (skipped + issue), Unapplied left out, 0 balance skipped
    const row = t.rows[0];
    expect(row[c('Tenant_Code')]).toBe('12-BSmithJohn');
    expect(row[c('Charge_Code')]).toBe(1200);
    expect(row[c('Amount')]).toBe(500);
    expect(row[c('Property_Code')]).toBe('b09');
    expect((row[c('Post_Month')] as Date).toISOString().slice(0, 10)).toBe('2025-12-01'); // month before Go Live
    expect((row[c('Invoice_Date')] as Date).toISOString().slice(0, 10)).toBe('2020-01-05');
    expect(row[c('IsReverse_JE')]).toBe(1);
    expect(row[c('Notes')]).toBe('Beginning Balance Deposit');
    expect(r.issues.some((i) => i.message.includes('Pet Deposit') && i.message.includes('no Charge Code'))).toBe(true);
  });

  it('needs a valid Go Live Date', () => {
    const r = buildFinDeposits([report('b09 x.xls')], { lookup: null, options: { values: {}, coa: COA } });
    expect(r.tables[0].rows).toHaveLength(0);
    expect(r.issues[0].message).toContain('Go Live Date');
  });

  it('reports a missing property code and uses the setting for a single report only', () => {
    const opts = { values: { goLiveDate: '2026-02-01', propertyCode: 'zz9' }, coa: COA };
    const one = buildFinDeposits([report('deposits.xls')], { lookup: null, options: opts });
    expect(one.tables[0].rows[0][one.tables[0].headers.indexOf('Property_Code')]).toBe('zz9');
    const two = buildFinDeposits([report('deposits.xls'), report('more.xls')], { lookup: null, options: opts });
    expect(two.tables[0].rows).toHaveLength(0);
    expect(two.issues.filter((i) => i.message.includes('Property Code missing'))).toHaveLength(2);
  });

  it('several properties in one run keep their own codes', () => {
    const r = buildFinDeposits([report('b09 a.xls'), report('b51 b.xls')], { lookup: null, options: { values: { goLiveDate: '2026-02-01' }, coa: COA } });
    const t = r.tables[0];
    expect(t.rows.map((x) => x[t.headers.indexOf('Property_Code')])).toEqual(['b09', 'b51']);
  });
});

const BASE = 'C:/OneDrive/OneDrive - Yardi Systems, Inc/Implementation/Lockwood/Validation/Boston Post';
const FILE = `${BASE}/deposite on hand/b09_country club apartments_depositsonhand.xls`;

describe.skipIf(!existsSync(FILE))('Security Deposit on the Boston Post report', () => {
  it('generates a row for every deposit with a balance', () => {
    const b = readFileSync(FILE);
    const files: InputFile[] = [{ name: 'b09_country club apartments_depositsonhand.xls', buffer: b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength) as ArrayBuffer, role: 'deposit', key: 'k' }];
    const r = runModule('security-deposit', files, undefined, {
      values: { goLiveDate: '2026-11-01' },
      coa: [{ source: 'Security Deposit', voyager: '1200', description: '' }, { source: 'Unapplied Deposit', voyager: '1210', description: '' }],
    });
    const t = r.tables[0];
    console.log('FinDeposits', t.rows.length, JSON.stringify(t.rows.slice(0, 2)), r.log, r.issues);
    expect(t.rows.length).toBe(89);
    expect(new Set(t.rows.map((x) => x[t.headers.indexOf('Property_Code')]))).toEqual(new Set(['b09']));
    const total = t.rows.reduce((n, x) => n + Number(x[t.headers.indexOf('Amount')]), 0);
    expect(total).toBe(52186); // "Total For Community" on the report
    expect(r.issues).toHaveLength(0);
  });
});
