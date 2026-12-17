import { describe, expect, it } from 'vitest';
import {
  normalizePersonNameForCompare,
  personNamesMatch,
} from './person-name.helpers';

describe('normalizePersonNameForCompare', () => {
  it('maps First Last and Last, First to the same key', () => {
    expect(normalizePersonNameForCompare('Atharv Bandewar')).toBe('ATHARV BANDEWAR');
    expect(normalizePersonNameForCompare('Bandewar, Atharv')).toBe('ATHARV BANDEWAR');
    expect(normalizePersonNameForCompare('Karen Fischer')).toBe('KAREN FISCHER');
    expect(normalizePersonNameForCompare('Fischer, Karen')).toBe('KAREN FISCHER');
  });

  it('handles multi-word first names', () => {
    expect(normalizePersonNameForCompare('John Michael Smith')).toBe('JOHN MICHAEL SMITH');
    expect(normalizePersonNameForCompare('Smith, John Michael')).toBe('JOHN MICHAEL SMITH');
    expect(normalizePersonNameForCompare('Bandewar, Atharv Santosh')).toBe('ATHARV SANTOSH BANDEWAR');
    expect(normalizePersonNameForCompare('Atharv Santosh Bandewar')).toBe('ATHARV SANTOSH BANDEWAR');
  });

  it('ignores case and extra spaces', () => {
    expect(normalizePersonNameForCompare('ATHARV BANDEWAR')).toBe('ATHARV BANDEWAR');
    expect(normalizePersonNameForCompare('Bandewar,  Atharv')).toBe('ATHARV BANDEWAR');
    expect(normalizePersonNameForCompare('bandewar, atharv')).toBe('ATHARV BANDEWAR');
  });
});

describe('personNamesMatch', () => {
  it('matches equivalent formats', () => {
    expect(personNamesMatch('Atharv Bandewar', 'Bandewar, Atharv')).toBe(true);
    expect(personNamesMatch('Karen Fischer', 'Fischer, Karen')).toBe(true);
    expect(personNamesMatch('John Smith', 'Smith, John')).toBe(true);
    expect(personNamesMatch('John Smith', 'John Smith')).toBe(true);
  });

  it('matches when Voyager has middle initial', () => {
    expect(personNamesMatch('Dayse Portillo', 'Dayse S. Portillo')).toBe(true);
    expect(personNamesMatch('Sandra Rodriguez', 'Sandra R. Rodriguez')).toBe(true);
  });

  it('strips (Current) for comparison only', () => {
    expect(personNamesMatch('Maria Del Carmen Garcia Flores', 'Maria Del Carmen Garcia Flores (Current)')).toBe(
      true,
    );
  });
});
