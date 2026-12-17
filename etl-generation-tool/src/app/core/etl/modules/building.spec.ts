import { describe, expect, it } from 'vitest';
import { SourceBook } from '../source-book';
import { validateTable } from '../../validation/table-validator';
import { buildAffBuilding, cleanState, formatDateText } from './building.etl';
import { utcDate } from '../excel-dates';

const HEADERS = [
  'Voyager Property Code', 'Voyager Building ID', 'Building Address', 'Building City', 'Building State', 'Building ZIP',
  'Building County', 'Acquisition or Rehab', 'BIN #', 'Date of Allocation', 'Placed In Service Date', 'First Credit Year',
];

function book(name: string, rows: (string | number)[][], headers = HEADERS) {
  return SourceBook.fromAoas(name, { 'Building Info': [['Building Info'], headers, ...rows] });
}

describe('Building helpers', () => {
  it('cleanState: 2-letter codes upper-cased, names mapped, unknown upper-cased', () => {
    expect(cleanState('ma')).toBe('MA');
    expect(cleanState(' massachusetts ')).toBe('MA');
    expect(cleanState('Narnia')).toBe('NARNIA');
    expect(cleanState('')).toBe('');
  });

  it('formatDateText: dates, bare years and defaults', () => {
    expect(formatDateText('3/5/2022', false)).toBe('3/5/2022');
    expect(formatDateText('2019', false)).toBe('1/1/2019');
    expect(formatDateText('', false)).toBe('');
    expect(formatDateText('', true)).toBe('1/1/1900');
    expect(formatDateText(null, true)).toBe('1/1/1900');
    expect(formatDateText(utcDate(2021, 7, 4), false)).toBe('7/4/2021');
  });
});

describe('C. Building (Populate_ETL_Aff_Building)', () => {
  it('routes the BIN by Acquisition/Rehab and skips NA', () => {
    const res = buildAffBuilding([
      book('a.xlsx', [
        ['P1', 'B1', '1 Main St', 'Boston', 'massachusetts', '02110', 'Suffolk', 'Acquisition', 'MA-1', '1/2/2020', '2/3/2020', '2019'],
        ['P1', 'B2', '2 Main St', 'Boston', 'MA', '02110', 'Suffolk', 'Rehab', 'MA-2', '', '', ''],
        ['P1', 'B3', '3 Main St', 'Boston', 'MA', '02110', 'Suffolk', 'Rehab', 'NA', '', '', ''],
      ]),
    ]);
    const t = res.tables[0];
    const c = (h: string) => t.headers.indexOf(h);
    expect(t.rows).toHaveLength(3);
    expect(t.rows[0][c('BIN_Acquisition')]).toBe('MA-1');
    expect(t.rows[0][c('BIN_Rehab')]).toBeNull();
    expect(t.rows[0][c('State')]).toBe('MA');
    expect(t.rows[1][c('BIN_Rehab')]).toBe('MA-2');
    expect(t.rows[2][c('BIN_Rehab')]).toBeNull();
    expect(t.rows[0][c('Property_Code')]).toBe('P1');
  });

  it('writes real dates and applies the 1900 default to Placed In Service only', () => {
    const t = buildAffBuilding([
      book('a.xlsx', [['P1', 'B1', 'x', 'y', 'MA', '02110', 'z', 'Rehab', 'R-1', '', '', '']]),
    ]).tables[0];
    const c = (h: string) => t.headers.indexOf(h);
    const placed = t.rows[0][c('Placed_In_Service_Date')];
    expect(placed).toBeInstanceOf(Date);
    expect((placed as Date).getUTCFullYear()).toBe(1900);
    expect(t.rows[0][c('Allocation_Date')]).toBeNull();
  });

  it('stops the whole run when a required source column is missing', () => {
    const res = buildAffBuilding([
      book('bad.xlsx', [['P1', 'B1', 'x']], ['Voyager Property Code', 'Voyager Building ID', 'Building Address']),
      book('good.xlsx', [['P1', 'B9', 'x', 'y', 'MA', '02110', 'z', 'Rehab', 'R-9', '', '', '']]),
    ]);
    expect(res.issues.some((i) => i.message.includes('Generation stopped'))).toBe(true);
    expect(res.tables[0].rows).toHaveLength(0);
  });

  it('validation: blank code, over 10 chars, and no BIN', () => {
    const t = buildAffBuilding([
      book('a.xlsx', [
        ['P1', 'ABCDEFGHIJK', 'x', 'y', 'MA', '02110', 'z', 'Rehab', 'R-1', '', '', ''],
        ['P1', 'B2', 'x', 'y', 'MA', '02110', 'z', 'Rehab', 'NA', '', '', ''],
      ]),
    ]).tables[0];
    const msgs = validateTable(t).map((i) => i.message);
    expect(msgs.some((m) => m.includes('cannot exceed 10'))).toBe(true);
    expect(msgs.some((m) => m.includes('Both BIN_Acquisition and BIN_Rehab are blank'))).toBe(true);
  });
});
