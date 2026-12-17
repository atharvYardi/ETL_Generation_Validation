import { describe, expect, it } from 'vitest';
import { findHeaderColumn, normalizeComparableDate, normalizeHeaderLabel } from './excel-common';
import { WorksheetAdapter } from './worksheet-adapter';

describe('normalizeHeaderLabel', () => {
  it('treats wrapped Config labels as equivalent to spaced file headers', () => {
    expect(normalizeHeaderLabel('MI/Vac\nDate')).toBe('MI/Vac Date');
    expect(normalizeHeaderLabel('Phone\nNumber')).toBe('Phone Number');
  });
});

describe('findHeaderColumn with wrapped headers', () => {
  it('finds MI/Vac Date when Config uses MI/Vac\\nDate', () => {
    const ws = WorksheetAdapter.fromMatrix('RR', [
      ['Apt Nbr', 'Tenant Name', 'MI/Vac Date'],
      ['1', 'Test, User', '03/31/17'],
    ]);
    expect(findHeaderColumn(ws, 'MI/Vac\nDate')).toBe(3);
  });
});

describe('normalizeComparableDate', () => {
  it('matches mm/dd/yy string to Date instance', () => {
    expect(normalizeComparableDate(' 03/31/17')).toBe('2017-03-31');
    expect(normalizeComparableDate(new Date(2017, 2, 31))).toBe('2017-03-31');
  });
});
