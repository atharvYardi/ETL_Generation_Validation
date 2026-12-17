import { describe, expect, it } from 'vitest';
import { SourceBook } from '../source-book';
import { buildAffUnits, buildUnitModule, cleanCurrencyToInteger, tenantKey } from './aff-units.etl';

const HEAD = ['Property Code', 'Unit Code', 'Utility Allowance (UA)', 'Market Unit Rent', 'Bedroom Size', 'Accessibility (mobility, vision, hearing)'];

const compliance = (name: string, rows: unknown[][]) =>
  Object.assign(SourceBook.fromAoas(name, { 'AMI & Unit Type Mapping': [HEAD, ...rows] }), { role: 'compliance' });

const rentRoll = (name: string, rows: unknown[][]) =>
  Object.assign(SourceBook.fromAoas(name, { Sheet1: [['Unit', 'Name'], ...rows] }), { role: 'rentroll' });

const ssn = (name: string, heads: unknown[][], contractA1: string) =>
  Object.assign(
    SourceBook.fromAoas(name, {
      Pivot: [[], [], ['Type of Resident', 'First Name', 'Last Name', 'Aff Unit'], ...heads],
      Baseline: [[contractA1]],
    }),
    { role: 'ssn' },
  );

const A1 = 'x'.repeat(202) + 'H12345678-1' + 'y'.repeat(20);

const rowsOf = (t: { headers: string[]; rows: unknown[][] }, h: string) => t.rows.map((r) => r[t.headers.indexOf(h)]);

describe('AffUnits helpers', () => {
  it('cleans currency to a whole number like CleanCurrencyToInteger', () => {
    expect(cleanCurrencyToInteger('$1,234.56')).toBe('1234');
    expect(cleanCurrencyToInteger(87.9)).toBe('87');
    expect(cleanCurrencyToInteger('n/a')).toBe('n/a');
    expect(cleanCurrencyToInteger(null)).toBe('');
  });

  it('builds the head-of-household key without a middle initial', () => {
    expect(tenantKey('Smith, John A')).toBe('smith|john');
    expect(tenantKey('Smith, John')).toBe('smith|john');
  });
});

describe('AffUnits from the Compliance Workbook', () => {
  const book = compliance('Boston Post Compliance.xlsx', [
    ['BPOST', '101', '$85.50', 900, 2, 'Mobility, Hearing'],
    ['BPOST', '102', 0, 950, 1, ''],
    ['BPOST', '', 0, 0, 1, ''],
  ]);

  it('needs only the Compliance Workbook', () => {
    const r = buildAffUnits([book], [], []);
    const t = r.tables[0];
    expect(t.sheet).toBe('ETL_AffUnits');
    expect(t.rows).toHaveLength(2);
    expect(rowsOf(t, 'Unit_Code')).toEqual(['101', '102']);
    expect(rowsOf(t, 'Property_Code')).toEqual(['BPOST', 'BPOST']);
    expect(rowsOf(t, 'Bedrooms')).toEqual([2, 1]);
    expect(rowsOf(t, 'Utility_Allowance')).toEqual(['85', '0']);
    expect(rowsOf(t, 'Is_Mobility_Impaired')).toEqual(['Y', null]);
    expect(rowsOf(t, 'Is_Hearing_Impaired')).toEqual(['Y', null]);
    expect(rowsOf(t, 'Is_Visually_Impaired')).toEqual([null, null]);
    expect(rowsOf(t, 'Alternate_Id')).toEqual([null, null]);
    expect(t.rows.map((_, i) => t.owners?.[i])).toEqual(['BPOST', 'BPOST']);
  });

  it('reports a workbook without the AMI sheet instead of failing', () => {
    const bad = Object.assign(SourceBook.fromAoas('other.xlsx', { Sheet1: [['x']] }), { role: 'compliance' });
    const r = buildAffUnits([bad, book], [], []);
    expect(r.tables[0].rows).toHaveLength(2);
    expect(r.issues.some((i) => i.file === 'other.xlsx')).toBe(true);
  });

  it('fills Alternate_Id, Contract_Number and Contract_Rent with a Rent Roll and an SSN Extract', () => {
    const rr = rentRoll('Rent Roll.xlsx', [['101', 'Smith, John A'], ['102', 'Nobody, Nora']]);
    const s = ssn('SSN.xlsx', [['Head of household', 'John', 'Smith', 'A-1'], ['Spouse', 'Jane', 'Smith', 'A-2']], A1);
    const t = buildAffUnits([book], [rr], [s]).tables[0];
    expect(rowsOf(t, 'Alternate_Id')).toEqual(['A-1', null]);
    expect(rowsOf(t, 'Contract_Number')).toEqual(['H12345678-1', null]);
    expect(rowsOf(t, 'Contract_Rent')).toEqual([900, null]);
  });

  it('skips Alternate_Id (and says so) when the SSN Extract has no Pivot or Baseline sheet', () => {
    const rr = rentRoll('Rent Roll.xlsx', [['101', 'Smith, John']]);
    const s = Object.assign(SourceBook.fromAoas('SSN.xlsx', { Sheet1: [['x']] }), { role: 'ssn' });
    const r = buildAffUnits([book], [rr], [s]);
    expect(r.tables[0].rows).toHaveLength(2);
    expect(rowsOf(r.tables[0], 'Alternate_Id')).toEqual([null, null]);
    expect(r.log.join('\n')).toMatch(/Pivot or Baseline/);
  });
});

describe('Unit module (CommUnits + AffUnits)', () => {
  it('gives only CommUnits unless AffUnits is ticked', () => {
    const r = buildUnitModule([compliance('c.xlsx', [['BPOST', '101', 0, 900, 2, '']])], { lookup: null });
    expect(r.tables.map((t) => t.sheet)).toEqual(['ETL_CommUnits']);
  });

  it('adds the AffUnits table when ticked, using the same Compliance Workbook', () => {
    const b = compliance('c.xlsx', [['BPOST', '101', 0, 900, 2, '']]);
    const r = buildUnitModule([b], { lookup: null, options: { objects: { communits: true, affunits: true } } });
    expect(r.tables.map((t) => t.sheet)).toEqual(['ETL_CommUnits', 'ETL_AffUnits']);
    expect(r.tables[1].rows).toHaveLength(1);
  });
});
