import { describe, expect, it } from 'vitest';
import { SourceBook } from '../source-book';
import { runModule } from '../etl-engine';
import { InputFile } from '../../models/etl.models';
import { buildNameKey, buildResident50059, normalizeFullNamePart, ROLE_RESRESIDENTS, ROLE_SSN } from './resident50059.etl';
import * as XLSX from 'xlsx';

const H = ['Property_Code', 'First_Name', 'Last_Name', 'Middle_Name', 'Social_Security_Number', 'Notes'];

function res(rows: (string | number)[][]): SourceBook {
  const b = SourceBook.fromAoas('ResResidents.xlsx', { Sheet1: [['ResTenants'], H, ...rows] });
  b.role = ROLE_RESRESIDENTS;
  return b;
}

function ssn(rows: (string | number)[][], type = 'Head of household'): SourceBook {
  const b = SourceBook.fromAoas('SSN.xlsx', {
    Pivot: [['Last Name', 'First Name', 'Middle Name', 'SSN number', 'Type Of Resident'], ...rows.map((r) => [...r, type])],
  });
  b.role = ROLE_SSN;
  return b;
}

describe('50059 name key', () => {
  it('normalises special characters and extra words (the examples in the macro)', () => {
    const keys = [
      buildNameKey('Shondara', 'Benn'),
      buildNameKey("Shondara'", "Benn'"),
      buildNameKey('Shondara aa', 'Benn'),
      buildNameKey('Shondara', 'Benn aggr'),
      buildNameKey('SHONDARA', 'BENN'),
    ];
    expect(new Set(keys)).toEqual(new Set(['BENN|SHONDARA']));
    expect(buildNameKey('', '')).toBe('');
    expect(normalizeFullNamePart(' mary-ann  o.brien, ')).toBe('MARY ANN OBRIEN');
  });
});

describe('50059 Residents (Resident50059.bas)', () => {
  it('updates flagged names/SSN from the Head of Household in the SSN extract', () => {
    const r = buildResident50059([
      res([
        ['P1', 'Ann', 'Lee', '', '111111111', 'keep'],
        ['P1', 'Bob', 'Ray', 'Q', '222222222', 'keep'],
        ['P1', 'Cy', 'Day', '', '333333333', 'keep'],
      ]),
      ssn([
        ['Lee', 'Ann', 'M', '111111111'], // middle name differs -> updated
        ['Ray', 'Bob', 'Q', '999999999'], // SSN differs -> updated
      ]),
    ]);
    const t = r.tables[0];
    const c = (h: string) => t.headers.indexOf(h);
    expect(t.sheet).toBe('ETL_ResTenants');
    expect(t.rows).toHaveLength(3);
    expect(t.rows[0][c('Middle_Name')]).toBe('M');
    expect(t.rows[0][c('Social_Security_Number')]).toBe('111111111'); // equal: not flagged, left as it was
    expect(t.rows[1][c('Social_Security_Number')]).toBe(999999999);
    expect(t.rows[1][c('Notes')]).toBe('keep');
    // Cy has no HOH match: untouched
    expect(t.rows[2][c('Social_Security_Number')]).toBe('333333333');
    expect(r.issues).toHaveLength(0);
  });

  it('only Head of Household rows are used', () => {
    const r = buildResident50059([res([['P1', 'Ann', 'Lee', '', '111', '']]), ssn([['Lee', 'Ann', 'M', '222']], 'Dependent')]);
    const t = r.tables[0];
    expect(t.rows[0][t.headers.indexOf('Social_Security_Number')]).toBe('111');
  });

  it('falls back to the name when the original SSN is not in the report column', () => {
    const r = buildResident50059([res([['P1', 'Ann', 'Lee', '', '', '']]), ssn([['Lee', 'Ann', 'M', '555']])]);
    const t = r.tables[0];
    expect(t.rows[0][t.headers.indexOf('Social_Security_Number')]).toBe(555);
  });

  it('requires both files', () => {
    const r = buildResident50059([res([['P1', 'Ann', 'Lee', '', '1', '']])]);
    expect(r.issues[0].message).toContain('Invalid or missing Report Path');
  });

  it('reports a missing Pivot sheet and leaves the ETL unchanged', () => {
    const bad = SourceBook.fromAoas('SSN.xlsx', { Other: [['x']] });
    bad.role = ROLE_SSN;
    const r = buildResident50059([res([['P1', 'Ann', 'Lee', '', '1', '']]), bad]);
    expect(r.issues.some((i) => i.message.includes("Sheet 'Pivot' not found"))).toBe(true);
    expect(r.tables[0].rows).toHaveLength(1);
  });

  it('stops when a required header is missing from the ResResidents file', () => {
    const b = SourceBook.fromAoas('R.xlsx', { S: [['x'], ['First_Name', 'Last_Name'], ['a', 'b']] });
    b.role = ROLE_RESRESIDENTS;
    const r = buildResident50059([b, ssn([])]);
    expect(r.issues[0].message).toContain('required headers not found');
    expect(r.tables[0].rows).toHaveLength(0);
  });

  it('runs end to end through the engine with file roles', () => {
    const toFile = (name: string, aoa: unknown[][], sheet: string, role: string): InputFile => {
      const wb = XLSX.utils.book_new();
      XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(aoa as never[][]), sheet);
      return { name, buffer: XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer, role };
    };
    const out = runModule(
      'resident',
      [
        toFile('res.xlsx', [['ResTenants'], H, ['P1', 'Ann', 'Lee', '', '1', '']], 'Sheet1', ROLE_RESRESIDENTS),
        toFile('ssn.xlsx', [['Last Name', 'First Name', 'Middle Name', 'SSN number', 'Type Of Resident'], ['Lee', 'Ann', '', '2', 'Head of Household']], 'Pivot', ROLE_SSN),
      ],
      undefined,
      { is50059: true },
    );
    expect(out.tables[0].rows[0][4]).toBe(2);
    // the standard flow (Resident.bas) is ported too: without files it simply has nothing to generate
    expect(runModule('resident', [], undefined, {}).tables[0].rows).toHaveLength(0);
  });
});
