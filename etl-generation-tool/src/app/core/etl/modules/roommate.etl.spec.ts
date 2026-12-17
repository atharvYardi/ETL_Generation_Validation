import { describe, expect, it } from 'vitest';
import { existsSync, readFileSync } from 'node:fs';
import { InputFile } from '../../models/etl.models';
import { runModule } from '../etl-engine';
import { SourceBook } from '../source-book';
import { buildRoommates } from './roommate.etl';

const book = (name: string, rows: unknown[][]) => Object.assign(SourceBook.fromAoas(name, { Sheet1: rows }), { role: 'active' });
const ctx = { lookup: null, options: { values: { today: '2026-10-28' } } };

describe('Roommate generation', () => {
  const rows = [
    ['Active Residents'],
    ['Apt#', 'Household Member Name', 'Relation', 'Date of Birth', 'Move In', 'Email', 'Phone Number'],
    [], // the macro matches header text + the cell below it, so the row under the header is blank here
    ['101', 'Smith, John A', 'Head of Household', '1/1/1980', '1/1/2020', '', ''],
    ['101', 'Smith, Jane', 'Spouse', '5/5/1982', '1/1/2020', 'jane@x.com', 'C: 555-1111'],
    ['101', 'Smith, Tim', 'Child', '3/3/2015', '1/1/2020', '', ''],
    ['102', 'Lee, Ann', 'Head of Household', '', '2/1/2021', '', ''],
  ];

  it('writes household members except the head of household', () => {
    const r = buildRoommates([book('b09 x_allactiveresidents.xls', rows)], ctx);
    const t = r.tables[0];
    const c = (h: string) => t.headers.indexOf(h);
    expect(t.rows).toHaveLength(2);
    const [jane, tim] = t.rows;
    expect(jane[c('Unit_Code')]).toBe('101');
    expect(jane[c('Property_Code')]).toBe('b09');
    expect(jane[c('Roommate_LastName')]).toBe('Smith');
    expect(jane[c('Roommate_FirstName')]).toBe('Jane');
    expect(jane[c('Roommate_Occupant')]).toBe(0); // adult
    expect(jane[c('Occupant_Type')]).toBe(1);
    expect(jane[c('Roommate_PhoneNumber4')]).toBe('555-1111');
    expect(jane[c('Ext_Ref_Roommate_Id')]).toBe(1);
    expect(jane[c('Ext_Ref_Tenant_Id')]).toBe('101SmithJohn');
    expect(tim[c('Roommate_Occupant')]).toBe(-1); // minor
    expect(tim[c('Occupant_Type')]).toBe(2);
    expect(tim[c('Ext_Ref_Roommate_Id')]).toBe(2);
  });

  it('gives the same output when "Roommate columns" is blank', () => {
    const blank = ['Unit_Code', 'Household Member Name', 'Relationship', 'Date of Birth', 'Roommate_MoveIn', 'Roommate_Email', 'Roommate_SSN', 'Phone Number'].map((target) => ({ source: '', target, flags: {} }));
    const plain = buildRoommates([book('b09 x_allactiveresidents.xls', rows)], ctx).tables[0].rows;
    const withBlank = buildRoommates([book('b09 x_allactiveresidents.xls', rows)], { lookup: null, options: { values: { today: '2026-10-28' }, mappings: { 'roommate-columns': blank } } }).tables[0].rows;
    expect(withBlank).toEqual(plain);
  });

  it('uses the columns entered in "Roommate columns" for a report with other header names', () => {
    const other = [
      ['Resident List'],
      ['Unit No', 'Resident', 'Role', 'Birth Date', 'Start', 'Mail', 'Tel'],
      [],
      ['101', 'Smith, John A', 'Head of Household', '1/1/1980', '1/1/2020', '', ''],
      ['101', 'Smith, Jane', 'Spouse', '5/5/1982', '1/1/2020', 'jane@x.com', 'C: 555-1111'],
      ['101', 'Smith, Tim', 'Child', '3/3/2015', '1/1/2020', '', ''],
    ];
    const m = (source: string, target: string) => ({ source, target, flags: {} });
    const mappings = {
      'roommate-columns': [
        m('Unit No', 'Unit_Code'),
        m('Resident', 'Household Member Name'),
        m('Role', 'Relationship'),
        m('Birth Date', 'Date of Birth'),
        m('Start', 'Roommate_MoveIn'),
        m('Mail', 'Roommate_Email'),
        m('Tel', 'Phone Number'),
      ],
    };
    const t = buildRoommates([book('b09 x_allactiveresidents.xls', other)], { lookup: null, options: { values: { today: '2026-10-28' }, mappings } }).tables[0];
    const c = (h: string) => t.headers.indexOf(h);
    expect(t.rows).toHaveLength(2);
    expect(t.rows[0][c('Unit_Code')]).toBe('101');
    expect(t.rows[0][c('Roommate_FirstName')]).toBe('Jane');
    expect(t.rows[0][c('Roommate_Email ')]).toBe('jane@x.com');
    expect(t.rows[0][c('Roommate_PhoneNumber4')]).toBe('555-1111');
    expect(t.rows[0][c('Ext_Ref_Tenant_Id')]).toBe('101SmithJohn');
    expect(t.rows[1][c('Occupant_Type')]).toBe(2);
    // without the mapping the same file is still reported, as before
    expect(buildRoommates([book('b09 x.xls', other)], ctx).issues.length).toBeGreaterThan(0);
  });

  it('reports a file without the household column', () => {
    const r = buildRoommates([book('b09 x.xls', [['a'], [1]])], ctx);
    expect(r.tables[0].rows).toHaveLength(0);
    expect(r.issues.length).toBeGreaterThan(0);
  });
});

const ACTIVE = 'C:/OneDrive/OneDrive - Yardi Systems, Inc/Implementation/Lockwood/Validation/Boston Post/active resindt report/';
const FILES = ['b09 country club apartments_allactiveresidents.xls', 'b51 glen ridge apartments_allactiveresidents.xls'];

describe.skipIf(!existsSync(ACTIVE + FILES[0]))('Roommate on the Boston Post active resident reports', () => {
  it('generates both properties', () => {
    const files: InputFile[] = FILES.map((n) => {
      const buf = readFileSync(ACTIVE + n);
      return { name: n, buffer: buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength) as ArrayBuffer, role: 'active' };
    });
    const r = runModule('roommate', files, undefined, {});
    console.log(r.log.join('\n'));
    console.log(r.issues.slice(0, 5).map((i) => `${i.column}: ${i.message}`));
    const t = r.tables[0];
    expect(t.rows.length).toBeGreaterThan(0);
    expect(new Set(t.owners).size).toBe(2);
    const idCol = t.headers.indexOf('Ext_Ref_Tenant_Id');
    expect(t.rows.every((row) => row[idCol])).toBe(true);
  });
});
