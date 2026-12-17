import { describe, expect, it } from 'vitest';
import { existsSync, readFileSync } from 'node:fs';
import { CoaLite, InputFile } from '../../models/etl.models';
import { runModule } from '../etl-engine';
import { SheetGrid } from '../sheet-grid';
import { SourceBook } from '../source-book';
import { buildChargesPrepay, findSourceHeaders, parseAmountValue, processPersonName } from './charges-prepay.etl';

const iso = (v: unknown) => (v as Date).toISOString().slice(0, 10);

const COA: CoaLite[] = [
  { source: 'Rent', voyager: '4010', description: 'Rent', subsidy: 'No', suspense: '' },
  { source: 'Late Charge', voyager: '4020', description: 'Late', subsidy: '', suspense: '' },
  { source: 'HAP Rent', voyager: '4030', description: 'HAP rent', subsidy: 'Yes', suspense: '' },
  { source: 'Unapplied Payment', voyager: '2000', description: 'Prepay', subsidy: 'No', suspense: 'No' },
  { source: 'HAP Suspense', voyager: '2100', description: 'HAP suspense', subsidy: 'Yes', suspense: 'Yes' },
];

const aging = (name: string, rows: unknown[][]) =>
  Object.assign(
    SourceBook.fromAoas(name, {
      Sheet1: [['A/R Aging Report'], [], ['Apt\nNbr', '\nName', '\nReceivable Type', '\nBalance'], ...rows],
    }),
    { role: 'aging' },
  );

const rows = [
  ['3', 'Garcia Flores, Maria Del Carmen (20462)', 'Unapplied Payment', -34],
  ['', 'Apt: 3 Total:', '', -34],
  ['4', 'Monzalvo, Zuriel (215409)', 'Rent', 500],
  ['', '', 'Late Charge', 60],
  ['', '', 'Current', 5],
  ['5', 'Roe, Rich', 'Mystery', 10],
  ['6', 'Doe, Jane', 'HAP Rent', 700],
  ['7', 'Poe, Pat', 'HAP Suspense', '(900.00)'],
  ['Apt Nbr', 'Name', 'Receivable Type', 'Balance'],
  ['Oakland (0372) continued...', '', '', ''],
  ['8', 'Zero, Zed', 'Unapplied Payment', 0],
];

const opts = (values: Record<string, string> = {}) => ({ lookup: null, options: { values: { goLiveDate: '2026-11-17', ...values }, coa: COA } });

describe('Charges & Prepayments helpers', () => {
  it('builds the PERSON text like ProcessPersonName', () => {
    expect(processPersonName('3', 'Garcia Flores, Maria Del Carmen')).toBe('3GarciaFloresMaria Del Carmen');
    expect(processPersonName('4', "O'Neil-Smith, Anna")).toBe('4ONeilSmithAnna');
    expect(processPersonName('9', '')).toBe('9');
    expect(processPersonName('9', 'Cher')).toBe('9Cher');
  });

  it('reads amounts like IsNumeric / ParseAmount', () => {
    expect(parseAmountValue(12.5)).toBe(12.5);
    expect(parseAmountValue('1,234.50')).toBe(1234.5);
    expect(parseAmountValue('(34.00)')).toBe(-34);
    expect(parseAmountValue('abc')).toBe(0);
    expect(parseAmountValue(null)).toBe(0);
  });

  it('finds headers split over lines, rows and neighbouring columns', () => {
    const g = SheetGrid.fromAoa([['x'], [], ['Apt', 'Other', 'Name', 'Receivable', 'Bal'], ['Nbr', '', '', 'Type', 'ance']]);
    expect(findSourceHeaders(g, 'Apt Nbr', 'Name', 'Receivable Type', 'Balance')).toEqual({ headerRow: 4, unit: 1, name: 3, charge: 4, balance: 5 });
  });
});

describe('Charges & Prepayments generation', () => {
  it('splits the report into FinCharges and FinPrePayments with the macro rules', () => {
    const r = buildChargesPrepay([aging('b09 country club_aged receivable.xls', rows)], opts());
    const [ch, pp] = r.tables;
    const c = (h: string) => ch.headers.indexOf(h);
    const p = (h: string) => pp.headers.indexOf(h);

    // charges: Rent, Late Charge (continuation row of unit 4), Mystery (not in the COA), HAP Rent
    expect(ch.rows).toHaveLength(4);
    const [rent, late, mystery, hap] = ch.rows;
    expect(rent[c('TRANNUM')]).toBe(1);
    expect(rent[c('PROPERTY')]).toBe('b09');
    expect(rent[c('PERSON')]).toBe('4MonzalvoZuriel');
    expect(rent[c('OFFSET')]).toBe(4010);
    expect(rent[c('AMOUNT')]).toBe(500);
    expect(iso(rent[c('DATE')])).toBe('2026-11-16'); // day before Go Live
    expect(iso(rent[c('POSTMONTH')])).toBe('2026-10-01'); // first of the month before Go Live
    expect(rent[c('NOTES')]).toBe('BEGINNING BALANCE');
    expect(rent[c('REF')]).toBe('BEGINNING BALANCE');
    expect(late[c('PERSON')]).toBe('4MonzalvoZuriel'); // blank unit / name rows inherit the tenant above
    expect(late[c('OFFSET')]).toBe(4020);
    expect(mystery[c('OFFSET')]).toBeNull();
    expect(hap[c('OFFSET')]).toBe(4030);
    expect(iso(hap[c('DATE')])).toBe('2026-10-01'); // subsidy charges are dated the first of the previous month
    expect(hap[c('REF')]).toBe(':HAP BEGINNING BALANCE');
    expect(r.issues.some((i) => i.column === 'OFFSET' && i.row === 5 && i.message.includes('Mystery'))).toBe(true);

    // prepayments: Unapplied Payment (prepay, amount made positive), HAP Suspense (suspense); the zero line is skipped
    expect(pp.rows).toHaveLength(2);
    const [a, b] = pp.rows;
    expect(a[p('Id')]).toBe(1);
    expect(a[p('Ext_Ref_Person_Id')]).toBe('3GarciaFloresMariaDelCarmen');
    expect(a[p('Amount')]).toBe(34);
    expect(a[p('Notes')]).toBe('Prepay Beginning Balance');
    expect(a[p('Property_Code')]).toBe('b09');
    expect(iso(a[p('Date')])).toBe('2026-11-16');
    expect(a[p('CheckNumber')]).toBe('PREPAY');
    expect(a[p('IsAutoApply')]).toBe(0);
    expect(b[p('Amount')]).toBe(900);
    expect(b[p('Notes')]).toBe(':HAP - 2100 - Prepayment to Suspense');
    expect(ch.owners).toEqual(['b09', 'b09', 'b09', 'b09']);
  });

  it('adds the PERSON prefix and needs a Go Live Date and a property code', () => {
    const r = buildChargesPrepay([aging('b09 x.xls', rows)], opts({ personPrefix: 'P' }));
    expect(r.tables[0].rows[0][r.tables[0].headers.indexOf('PERSON')]).toBe('P4MonzalvoZuriel');

    const none = buildChargesPrepay([aging('b09 x.xls', rows)], opts({ goLiveDate: '' }));
    expect(none.tables[0].rows).toHaveLength(0);
    expect(none.issues.some((i) => i.message === 'Missing Go Live Date.')).toBe(true);

    const noProp = buildChargesPrepay([aging('aging.xls', rows)], opts());
    expect(noProp.tables[0].rows).toHaveLength(0);
    expect(noProp.issues.some((i) => i.message.includes('Property Code missing'))).toBe(true);
  });

  it('reports a report without the mapped columns', () => {
    const odd = Object.assign(SourceBook.fromAoas('b09 odd.xls', { Sheet1: [['a', 'b'], [1, 2]] }), { role: 'aging' });
    const r = buildChargesPrepay([odd], opts());
    expect(r.issues.some((i) => i.message.includes('Could not find the required column headers'))).toBe(true);
  });
});

const AR = 'C:/OneDrive/OneDrive - Yardi Systems, Inc/Implementation/Lockwood/Validation/Boston Post/AR/b09_country club apartments_aged receivable.xls';

function file(path: string, role: string): InputFile {
  const buf = readFileSync(path);
  return { name: path.split('/').pop()!, buffer: buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength) as ArrayBuffer, role };
}

describe.skipIf(!existsSync(AR))('Charges & Prepayments on the Boston Post A/R aging', () => {
  it('generates through the engine', () => {
    const coa: CoaLite[] = [
      { source: 'Rent', voyager: '4010', description: '', subsidy: 'No', suspense: '' },
      { source: 'Late Charge', voyager: '4020', description: '', subsidy: 'No', suspense: '' },
      { source: 'Unapplied Payment', voyager: '2000', description: '', subsidy: 'No', suspense: 'No' },
    ];
    const r = runModule('charges-prepayments', [file(AR, 'aging')], undefined, { values: { goLiveDate: '2026-11-01' }, coa });
    const [ch, pp] = r.tables;
    console.log(r.log.join('\n'));
    console.log(r.issues.slice(0, 5).map((i) => `${i.column}@${i.row}: ${i.message}`));
    expect(ch.rows.length).toBeGreaterThan(5);
    expect(pp.rows.length).toBeGreaterThan(0);
    expect(ch.rows[0][ch.headers.indexOf('PERSON')]).not.toBeNull();
  });
});
