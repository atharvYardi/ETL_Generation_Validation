import { describe, expect, it } from 'vitest';
import {
  bostonPostTenantsMatch,
  compareBostonPostUnitsForSort,
  normalizeBostonPostUnitKey,
} from './tenant-name.helpers';

describe('normalizeBostonPostUnitKey', () => {
  it('treats 05 and 5 as the same unit', () => {
    expect(normalizeBostonPostUnitKey('05')).toBe('5');
    expect(normalizeBostonPostUnitKey('5')).toBe('5');
    expect(normalizeBostonPostUnitKey('008')).toBe('8');
  });

  it('sorts units numerically not as strings', () => {
    const units = ['5', '51', '6', '1', '08'];
    units.sort(compareBostonPostUnitsForSort);
    expect(units.map(normalizeBostonPostUnitKey)).toEqual(['1', '5', '6', '8', '51']);
  });
});

describe('bostonPostTenantsMatch', () => {
  it('matches when Voyager has middle initial and source does not', () => {
    expect(bostonPostTenantsMatch('Dayse Portillo', 'Dayse S. Portillo')).toBe(true);
    expect(bostonPostTenantsMatch('Sandra Rodriguez', 'Sandra R. Rodriguez')).toBe(true);
  });
});
