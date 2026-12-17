import { describe, expect, it } from 'vitest';
import { existsSync, readFileSync } from 'node:fs';
import { InputFile } from '../../models/etl.models';
import { validateTable } from '../../validation/table-validator';
import { runModule } from '../etl-engine';
import { dateToSerial } from '../excel-dates';
import { SourceBook } from '../source-book';
import { buildResidents, parseTenantName } from './resident.etl';

/** A date-formatted cell (a serial number with a date format), so SheetGrid returns an exact date without a time of day. */
const d = (y: number, m: number, day: number) => ({ t: 'n', v: dateToSerial(new Date(Date.UTC(y, m - 1, day))), z: 'mm/dd/yy' });
const iso = (v: unknown) => (v as Date).toISOString().slice(0, 10);

const rentRoll = (name: string, rows: unknown[][]) =>
  Object.assign(
    SourceBook.fromAoas(name, {
      Sheet1: [['Apt Nbr', 'Tenant Name', 'MI/Vac Date', 'Lease From', 'Lease Expire'], ...rows],
    }),
    { role: 'rentroll' },
  );

const active = (name: string, rows: unknown[][]) =>
  Object.assign(
    SourceBook.fromAoas(name, {
      Sheet1: [
        ['All Active Residents Report'],
        ['Community', 'Apt#', 'Household Member Name', 'Relation', 'SSN', 'Phone Number', 'Email'],
        ...rows,
      ],
    }),
    { role: 'active' },
  );

const commUnits = (rows: unknown[][]) =>
  Object.assign(
    SourceBook.fromAoas('ETL_All_CommUnits.xlsx', {
      Sheet1: [['CommUnits'], ['Property_Code', 'Unit_Code', 'Address_1', 'Address_2', 'City', 'State', 'Zip_Code'], ...rows],
    }),
    { role: 'communit' },
  );

const opts = { lookup: null, options: { values: { today: '2026-10-28' } } };

describe('Resident helpers', () => {
  it('parses tenant names like ParseTenantName', () => {
    expect(parseTenantName('Hernandez Ramirez, Librada')).toBe('Hernandez RamirezLibrada');
    expect(parseTenantName('Monte, Nicole M')).toBe('MonteNicole');
    expect(parseTenantName('Garcia Flores, Maria Del Carmen')).toBe('Garcia FloresMaria Del');
    expect(parseTenantName('Cher Bono')).toBe('CherBono');
    expect(parseTenantName('')).toBe('');
  });
});

describe('Resident generation (standard flow)', () => {
  const rr = rentRoll('b09 country club_community rent roll.xls', [
    ['1', 'Hernandez Ramirez, Librada', d(2017, 3, 31), null, null],
    ['2', 'Garcia Flores, Maria Del Carmen', d(2020, 2, 1), d(2025, 2, 1), d(2026, 1, 31)],
    ['3', '--VACANT--', d(2026, 6, 13), null, null],
    ['4', 'Monte, Nicole M', d(2015, 4, 24), d(2025, 4, 1), null],
    ['', 'Total', null, null, null],
    ['', '', null, null, null],
  ]);
  const ar = active('b09 country club_allactiveresidents.xls', [
    ['CC', '1', 'Hernandez Ramirez, Librada', 'Head of household', '', '(760) 978-4600', ''],
    ['CC', '1', 'Garcia, Stephanie', 'Dependent', '191-99-6544', '(760) 978-4600', ''],
    ['CC', '2', 'Garcia Flores, Maria Del Carmen', 'Head of household', '477-97-9188', 'C: (442) 615-9605', 'maria@example.com'],
    ['CC', '4', 'Monte, Nicole M', 'HOH', '606-41-9022', 'W: 555-1111', ''],
  ]);
  const comm = commUnits([
    ['b09', '1', '100 Main St', '', 'Vista', 'CA', 92083],
    ['B09', '2', '100 Main St', 'Apt 2', 'Vista', 'CA', '92083'],
    ['b51', '1', '9 Other Rd', '', 'Elsewhere', 'NV', '89001'],
  ]);

  it('writes one row per tenant with the macro / Sheet15 results', () => {
    const r = buildResidents([rr, ar, comm], opts);
    const t = r.tables[0];
    const c = (h: string) => t.headers.indexOf(h);
    expect(t.rows).toHaveLength(3); // vacant and total lines are left out
    const [a, b, m] = t.rows;

    expect(a[c('Property_Code')]).toBe('b09');
    expect(a[c('Unit_Code')]).toBe('1');
    expect(a[c('Last_Name')]).toBe('Hernandez Ramirez');
    expect(a[c('First_Name')]).toBe('Librada');
    expect(a[c('Ext_Ref_Tenant_Id')]).toBe('1Hernandez RamirezLibrada');
    expect(a[c('Status')]).toBe(0);
    expect(a[c('Move_In_Date')]).toBe('3/31/2017'); // text, like the "@" cell
    expect(iso(a[c('Lease_Sign_Date')])).toBe('2017-03-31'); // Sheet15 copies Move_In_Date
    expect(iso(a[c('Lease_From_Date')])).toBe('2017-03-31'); // FixLeaseDates
    expect(iso(a[c('Lease_To_Date')])).toBe('2018-03-31');
    expect(a[c('Address1')]).toBe('100 Main St');
    expect(a[c('Zipcode')]).toBe('92083');
    expect(a[c('Phone_Number_2')]).toBe('(760) 978-4600');
    expect(a[c('Social_Security_Number')]).toBeNull(); // the head of household has no SSN in the report

    expect(b[c('First_Name')]).toBe('Maria Del'); // second name kept when longer than one letter
    expect(b[c('Ext_Ref_Tenant_Id')]).toBe('2Garcia FloresMaria Del');
    expect(b[c('Social_Security_Number')]).toBe('477-97-9188');
    expect(b[c('Email')]).toBe('maria@example.com');
    expect(b[c('Phone_Number_4')]).toBe('(442) 615-9605'); // "C:" = cell
    expect(b[c('Phone_Number_2')]).toBeNull();
    expect(b[c('Middle_Name')]).toBeNull();
    expect(b[c('Lease_From_Date')]).toBe('2/1/2025'); // taken from the report: stays text
    expect(b[c('Lease_To_Date')]).toBe('1/31/2026');
    expect(b[c('Address1')]).toBe('100 Main St'); // property code matched without regard to case
    expect(b[c('Address2')]).toBe('Apt 2');

    expect(m[c('First_Name')]).toBe('Nicole'); // the middle initial is dropped
    expect(m[c('Middle_Name')]).toBe('M');
    expect(m[c('Phone_Number_1')]).toBe('555-1111'); // "W:" = work
    expect(m[c('Lease_From_Date')]).toBe('4/1/2025'); // kept
    expect(iso(m[c('Lease_To_Date')])).toBe('2016-04-23'); // Move-In Date + 365 days (not From + 1 year)
    expect(m[c('Address1')]).toBeNull(); // no CommUnit row for unit 4
  });

  it('validates like Sheet15', () => {
    const t = buildResidents([rr, ar, comm], opts).tables[0];
    const issues = validateTable(t);
    expect(issues.some((i) => i.row === 5 && i.column === 'Address1' && i.message === 'Address1 cannot be blank')).toBe(true);
    expect(issues.some((i) => i.row === 3 && i.column === 'Address1')).toBe(false);
    expect(issues.some((i) => i.column === 'Tenant_Code')).toBe(false); // Ext_Ref_Tenant_Id is filled
    expect(issues.some((i) => i.column === 'Move_Out_Date')).toBe(false); // Status 0
  });

  it('keeps properties apart and pairs the reports by file name', () => {
    const rr2 = rentRoll('b51 glen ridge_community rent roll.xls', [['1', 'Lopez, Ana', d(2022, 1, 1), null, null]]);
    const ar2 = active('b51 glen ridge_allactiveresidents.xls', [['GR', '1', 'Lopez, Ana', 'Head', '123-45-6789', '', 'ana@example.com']]);
    const r = buildResidents([rr, ar, rr2, ar2, comm], opts);
    const t = r.tables[0];
    const c = (h: string) => t.headers.indexOf(h);
    expect(t.rows).toHaveLength(4);
    expect(t.owners).toEqual(['b09', 'b09', 'b09', 'b51']);
    const last = t.rows[3];
    expect(last[c('Property_Code')]).toBe('b51');
    expect(last[c('Address1')]).toBe('9 Other Rd'); // not the b09 address of unit 1
    expect(last[c('Social_Security_Number')]).toBe('123-45-6789');
    expect(last[c('Email')]).toBe('ana@example.com');
  });

  it('reports a rent roll whose property cannot be told and a property without an Active Resident report', () => {
    const noName = rentRoll('rent roll.xls', [['1', 'Lopez, Ana', d(2022, 1, 1), null, null]]);
    const r1 = buildResidents([noName], opts);
    expect(r1.tables[0].rows).toHaveLength(0);
    expect(r1.issues.some((i) => i.message.includes('Property Code missing'))).toBe(true);

    const r2 = buildResidents([noName], { lookup: null, options: { values: { propertyCode: 'x1', today: '2026-10-28' } } });
    expect(r2.tables[0].rows).toHaveLength(1);
    expect(r2.issues.some((i) => i.message.includes('No All Active Resident report for property x1'))).toBe(true);
  });

  it('follows the mapping page: a changed target column and a skipped column', () => {
    const r = buildResidents([rr, ar], {
      lookup: null,
      options: {
        values: { today: '2026-10-28' },
        mappings: {
          'resident-columns': [
            { source: 'Apt Nbr', target: 'Unit_Code' },
            { source: 'Tenant Name', target: 'First_Name' },
            { source: 'Tenant Name', target: 'Last_Name' },
            { source: 'Email', target: 'Email' },
            { source: '', target: 'Status' },
          ],
        },
      },
    });
    const t = r.tables[0];
    const c = (h: string) => t.headers.indexOf(h);
    expect(t.rows).toHaveLength(3);
    expect(t.rows[0][c('Move_In_Date')]).toBeNull(); // not mapped
    expect(t.rows[1][c('Email')]).toBe('maria@example.com');
  });
});

describe('Resident lease date fallback (Move-In Date)', () => {
  // Lease Sign Date is not a Rent Roll column the mapping page knows by default, so it is mapped here.
  const mappings = {
    'resident-columns': [
      { source: 'Apt Nbr', target: 'Unit_Code' },
      { source: 'Tenant Name', target: 'First_Name' },
      { source: 'Tenant Name', target: 'Last_Name' },
      { source: 'MI/Vac Date', target: 'Move_In_Date' },
      { source: 'Lease Sign', target: 'Lease_Sign_Date' },
      { source: 'Lease From', target: 'Lease_From_Date' },
      { source: 'Lease Expire', target: 'Lease_To_Date' },
    ],
  };
  const run = (rows: unknown[][]) => {
    const book = Object.assign(
      SourceBook.fromAoas('b09 x_community rent roll.xls', {
        Sheet1: [['Apt Nbr', 'Tenant Name', 'MI/Vac Date', 'Lease Sign', 'Lease From', 'Lease Expire'], ...rows],
      }),
      { role: 'rentroll' },
    );
    const r = buildResidents([book], { lookup: null, options: { values: { today: '2026-10-28' }, mappings } });
    const t = r.tables[0];
    const c = (h: string) => t.headers.indexOf(h);
    return { r, t, c };
  };

  it('example 1: all three dates blank -> Move-In, Move-In, Move-In + 365 days', () => {
    const { r, t, c } = run([['1', 'Lee, Ann', d(2026, 1, 15), null, null, null]]);
    expect(iso(t.rows[0][c('Lease_Sign_Date')])).toBe('2026-01-15');
    expect(iso(t.rows[0][c('Lease_From_Date')])).toBe('2026-01-15');
    expect(iso(t.rows[0][c('Lease_To_Date')])).toBe('2027-01-15');
    // using the Move-In Date is the normal fallback: it is not a validation error, only the run log mentions it
    expect(r.issues.some((i) => i.message.includes('Default lease dates'))).toBe(false);
    expect(r.log.some((l) => l.includes('default lease dates derived from the Move-In Date for 1 resident'))).toBe(true);
  });

  it('example 2: an existing Lease Sign Date is kept', () => {
    const { r, t, c } = run([['1', 'Lee, Ann', d(2026, 3, 1), d(2026, 2, 20), null, null]]);
    expect(t.rows[0][c('Lease_Sign_Date')]).toBe('2/20/2026'); // the Rent Roll value, untouched (text like the macro's "@" cells)
    expect(iso(t.rows[0][c('Lease_From_Date')])).toBe('2026-03-01');
    expect(iso(t.rows[0][c('Lease_To_Date')])).toBe('2027-03-01');
    expect(r.issues.some((i) => i.message.includes('Lease_Sign_Date ='))).toBe(false);
  });

  it('never overwrites dates that exist, and logs nothing when nothing was derived', () => {
    const { r, t, c } = run([['1', 'Lee, Ann', d(2026, 1, 15), d(2025, 12, 1), d(2026, 1, 1), d(2026, 12, 31)]]);
    expect(t.rows[0][c('Lease_Sign_Date')]).toBe('12/1/2025');
    expect(t.rows[0][c('Lease_From_Date')]).toBe('1/1/2026');
    expect(t.rows[0][c('Lease_To_Date')]).toBe('12/31/2026');
    expect(r.issues.some((i) => i.message.startsWith('Default lease dates'))).toBe(false);
  });

  it('only derives the missing Lease To Date and warns when it falls before the existing Lease From Date', () => {
    const { r, t, c } = run([['1', 'Lee, Ann', d(2015, 4, 24), d(2015, 4, 24), d(2025, 4, 1), null]]);
    expect(t.rows[0][c('Lease_From_Date')]).toBe('4/1/2025');
    expect(iso(t.rows[0][c('Lease_To_Date')])).toBe('2016-04-23');
    expect(r.issues.some((i) => i.message.includes('is before the Lease_From_Date'))).toBe(true);
  });

  it('leaves the dates blank when there is no Move-In Date', () => {
    const { t, c } = run([['1', 'Lee, Ann', null, null, null, null]]);
    expect(t.rows[0][c('Lease_From_Date')]).toBeNull();
    expect(t.rows[0][c('Lease_To_Date')]).toBeNull();
  });

  it('spans a leap day exactly 365 days (not one calendar year)', () => {
    const { t, c } = run([['1', 'Lee, Ann', d(2027, 3, 1), null, null, null]]);
    expect(iso(t.rows[0][c('Lease_To_Date')])).toBe('2028-02-29'); // 2028 is a leap year: 365 days, not 03/01/2028
  });
});

// ------------------------------------------------------------------ real reports (skipped when the sample folder is not there)

const BASE = 'C:/OneDrive/OneDrive - Yardi Systems, Inc/Implementation/Lockwood/Validation/Boston Post';
const RR = `${BASE}/rentroll/b09 country club apartments_community rent roll.xls`;
const AR = `${BASE}/active resindt report/b09 country club apartments_allactiveresidents.xls`;
const RR2 = `${BASE}/rentroll/b51 glen ridge apartments_community rent roll.xls`;
const AR2 = `${BASE}/active resindt report/b51 glen ridge apartments_allactiveresidents.xls`;
const real = existsSync(RR) && existsSync(AR) && existsSync(RR2) && existsSync(AR2);

function file(path: string, role: string): InputFile {
  const buf = readFileSync(path);
  return { name: path.split('/').pop()!, buffer: buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength) as ArrayBuffer, role };
}

describe.skipIf(!real)('Resident generation on the Boston Post reports', () => {
  it('generates both properties through the engine', () => {
    const r = runModule('resident', [file(RR, 'rentroll'), file(AR, 'active'), file(RR2, 'rentroll'), file(AR2, 'active')], undefined, {
      values: { today: '2026-10-28' },
    });
    const t = r.tables[0];
    const c = (h: string) => t.headers.indexOf(h);
    console.log(r.log.join('\n'));
    const byProp = (p: string) => t.rows.filter((row) => row[c('Property_Code')] === p);
    expect(byProp('b09').length).toBeGreaterThan(50);
    expect(byProp('b51').length).toBeGreaterThan(10);
    expect(t.rows.every((row) => String(row[c('Ext_Ref_Tenant_Id')] ?? '') !== '')).toBe(true);
    const first = byProp('b09')[0];
    expect(first[c('Last_Name')]).toBe('Hernandez Ramirez');
    expect(first[c('First_Name')]).toBe('Librada');
    expect(first[c('Status')]).toBe(0);
    console.log(t.headers.map((h, i) => `${h}=${JSON.stringify(first[i])}`).filter((x) => !x.endsWith('=null')).join('\n'));
    console.log(`issues: ${r.issues.length}`, r.issues.slice(0, 4).map((i) => `${i.column}@${i.row}: ${i.message}`));
  });
});
