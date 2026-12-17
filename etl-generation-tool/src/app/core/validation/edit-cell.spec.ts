import { describe, expect, it } from 'vitest';
import { EtlTable } from '../models/etl.models';
import { utcDate } from '../etl/excel-dates';
import { applyCellEdit, parseCellText } from './edit-cell';
import { validateTable } from './table-validator';

const LONG = 'R'.repeat(31);

function reasons(): EtlTable {
  return {
    sheet: 'ETL_Rescancelreasons',
    title: 'Reasons',
    headers: ['Property_Code', 'Ref_Property_ID', 'Reasons', 'Contact_Results'],
    rows: [
      ['b09', null, 'Passed screening', null],
      ['b09', null, LONG, -1],
    ],
  };
}

describe('parseCellText', () => {
  it('keeps the column type', () => {
    expect(parseCellText('12', 5)).toBe(12);
    expect(parseCellText('abc', 5)).toBe('abc');
    expect(parseCellText('007', 'b09')).toBe('007');
    expect(parseCellText('', 'x')).toBeNull();
    expect((parseCellText('3/4/2024', utcDate(2020, 1, 1)) as Date).getTime()).toBe(utcDate(2024, 3, 4).getTime());
  });
});

describe('applyCellEdit', () => {
  it('stores the edit without mutating the original and re-validates the sheet', () => {
    const t = reasons();
    const before = validateTable(t);
    expect(before.map((e) => e.row)).toEqual([4]);

    const out = applyCellEdit([t], before, 0, { row: 1, col: 2, value: 'Short reason' });
    expect(t.rows[1][2]).toBe(LONG);
    expect(out.tables[0].rows[1][2]).toBe('Short reason');
    expect(out.issues).toEqual([]);

    const bad = applyCellEdit(out.tables, out.issues, 0, { row: 0, col: 2, value: LONG });
    expect(bad.issues.map((e) => `${e.column}@${e.row}`)).toEqual(['Reasons@3']);
  });

  it('ignores an unchanged value', () => {
    const t = reasons();
    const out = applyCellEdit([t], [], 0, { row: 0, col: 0, value: 'b09' });
    expect(out.tables[0]).toBe(t);
  });
});
