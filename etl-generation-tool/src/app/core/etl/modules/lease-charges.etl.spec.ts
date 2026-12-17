import { describe, expect, it } from 'vitest';
import { existsSync, readFileSync } from 'node:fs';
import { InputFile } from '../../models/etl.models';
import { validateTable } from '../../validation/table-validator';
import { runModule } from '../etl-engine';
import { SourceBook } from '../source-book';
import { buildLeaseCharges, splitTenantName } from './lease-charges.etl';

const iso = (v: unknown) => (v as Date).toISOString().slice(0, 10);
const withRole = (b: SourceBook, role: string) => Object.assign(b, { role });

const rentRoll = (name: string) =>
  withRole(
    SourceBook.fromAoas(name, {
      Sheet1: [
        ['Apt Nbr', 'Tenant Name', 'Rent', 'Subsidy'],
        ['1', 'Hernandez Ramirez, Librada', 1166, 0],
        ['2 B', 'Smith, John Q', 1449, 300],
        ['3', '--VACANT--', 1000, 0],
        ['Apt Nbr', 'Tenant Name', 'Rent', 'Subsidy'], // repeated header
        ['4', 'Doe, Jane', 0, 0],
        ['5', 'Roe, Rich', null, 250],
      ],
    }),
    'rentroll',
  );

const ssn = withRole(
  SourceBook.fromAoas('ssn.xlsx', {
    Pivot: [[], [], ['Type of Resident', 'First Name', 'Last Name'], ['Head of household', 'John', 'Smith'], ['Dependent', 'Rich', 'Roe']],
  }),
  'ssn',
);

const opts = (values: Record<string, string> = {}) => ({ lookup: null, options: { values: { goLiveDate: '2026-11-17', ...values } } });

describe('Lease Charges helpers', () => {
  it('splits "Last, First M" and drops a middle initial', () => {
    expect(splitTenantName('Smith, John Q')).toEqual({ last: 'Smith', first: 'John' });
    expect(splitTenantName('Smith, John Q.')).toEqual({ last: 'Smith', first: 'John' });
    expect(splitTenantName('Smith, Mary Ann')).toEqual({ last: 'Smith', first: 'Mary Ann' });
    expect(splitTenantName('Cher')).toEqual({ last: 'Cher', first: '' });
  });
});

describe('Lease Charges generation', () => {
  it('writes one row per non-zero charge column with the macro layout', () => {
    const r = buildLeaseCharges([rentRoll('b09 country club_rent roll.xls')], opts());
    const t = r.tables[0];
    const c = (h: string) => t.headers.indexOf(h);
    // 1: Rent; 2 B: Rent + Subsidy; 3 vacant, header row and Doe (0 / 0) skipped; 5: Subsidy only
    expect(t.rows).toHaveLength(4);
    const [a, b, s, e] = t.rows;
    expect(a[c('Ext_Ref_Tenant_Id')]).toBe('1HernandezRamirezLibrada');
    expect(a[c('Charge_Code')]).toBe('rent');
    expect(a[c('Amount')]).toBe(1166);
    expect(a[c('Property_Code')]).toBe('b09');
    expect(iso(a[c('From_Date')])).toBe('2026-11-01'); // first day of the Go Live month
    expect(a[c('Is_Hold')]).toBeNull();
    expect(b[c('Ext_Ref_Tenant_Id')]).toBe('2BSmithJohn'); // letters and digits only
    expect(s[c('Charge_Code')]).toBe('sub');
    expect(s[c('Amount')]).toBe(300);
    expect(s[c('Is_Hold')]).toBe(-1); // subsidy charge
    expect(e[c('Ext_Ref_Tenant_Id')]).toBe('5RoeRich');
    expect(validateTable(t)).toHaveLength(0);
  });

  it('keeps 50059 tenants (SSN Pivot heads of household) out of charges not marked for 50059', () => {
    const mappings = {
      'lease-charges': [
        { source: 'Rent', target: 'rent', flags: { subsidy: 'No', for50059: 'No' } },
        { source: 'Subsidy', target: 'sub', flags: { subsidy: 'Yes', for50059: 'Yes' } },
      ],
    };
    const r = buildLeaseCharges([rentRoll('b09 x.xls'), ssn], { lookup: null, options: { values: { goLiveDate: '2026-11-17' }, mappings } });
    const t = r.tables[0];
    const c = (h: string) => t.headers.indexOf(h);
    const smith = t.rows.filter((row) => String(row[c('Ext_Ref_Tenant_Id')]).startsWith('2B'));
    expect(smith.map((row) => row[c('Charge_Code')])).toEqual(['sub']); // Rent dropped, Subsidy kept
    expect(t.rows).toHaveLength(3);
  });

  it('needs a valid Go Live Date and a property code', () => {
    const bad = buildLeaseCharges([rentRoll('b09 x.xls')], opts({ goLiveDate: 'soon' }));
    expect(bad.tables[0].rows).toHaveLength(0);
    expect(bad.issues.some((i) => i.message.includes('Go Live Date is not valid'))).toBe(true);

    const noProp = buildLeaseCharges([rentRoll('rent roll.xls')], opts());
    expect(noProp.tables[0].rows).toHaveLength(0);
    expect(noProp.issues.some((i) => i.message.includes('Property Code missing'))).toBe(true);

    const manual = buildLeaseCharges([rentRoll('rent roll.xls')], opts({ propertyCode: 'x1' }));
    expect(manual.tables[0].rows).toHaveLength(4);
  });

  it('reports a rent roll without the mapped charge columns', () => {
    const odd = withRole(SourceBook.fromAoas('b09 odd.xls', { Sheet1: [['Apt Nbr', 'Tenant Name', 'Other'], ['1', 'A, B', 5]] }), 'rentroll');
    const r = buildLeaseCharges([odd], opts());
    expect(r.tables[0].rows).toHaveLength(0);
    expect(r.issues.some((i) => i.message.includes('None of the charge columns'))).toBe(true);
  });
});

const BASE = 'C:/OneDrive/OneDrive - Yardi Systems, Inc/Implementation/Lockwood/Validation/Boston Post';
const RR = `${BASE}/rentroll/b09 country club apartments_community rent roll.xls`;
const RR2 = `${BASE}/rentroll/b51 glen ridge apartments_community rent roll.xls`;

function file(path: string, role: string): InputFile {
  const buf = readFileSync(path);
  return { name: path.split('/').pop()!, buffer: buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength) as ArrayBuffer, role };
}

describe.skipIf(!(existsSync(RR) && existsSync(RR2)))('Lease Charges on the Boston Post rent rolls', () => {
  it('generates both properties through the engine', () => {
    const r = runModule('lease-charges', [file(RR, 'rentroll'), file(RR2, 'rentroll')], undefined, { values: { goLiveDate: '2026-11-01' } });
    const t = r.tables[0];
    const c = (h: string) => t.headers.indexOf(h);
    console.log(r.log.join('\n'));
    expect(t.rows.filter((x) => x[c('Property_Code')] === 'b09').length).toBeGreaterThan(50);
    expect(t.rows.filter((x) => x[c('Property_Code')] === 'b51').length).toBeGreaterThan(10);
    expect(t.rows[0][c('Ext_Ref_Tenant_Id')]).toBe('1HernandezRamirezLibrada');
    expect(t.rows[0][c('Amount')]).toBe(1166);
    expect(r.issues).toHaveLength(0);
  });
});
