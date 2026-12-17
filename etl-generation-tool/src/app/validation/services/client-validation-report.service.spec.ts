import { describe, expect, it } from 'vitest';
import { uniqueSheetName } from './client-validation-report.service';

describe('uniqueSheetName (all-properties client report)', () => {
  it('removes characters Excel rejects and keeps names within 31 characters', () => {
    const used = new Set<string>();
    expect(uniqueSheetName('b09: Country/Club [A]?*', used)).toBe('b09_ Country_Club _A___');
    expect(uniqueSheetName('x'.repeat(50), used)).toHaveLength(31);
  });

  it('never repeats a name (case-insensitive) and never truncates the suffix away', () => {
    const used = new Set<string>(['summary']);
    const long = 'P'.repeat(40);
    const a = uniqueSheetName(long, used);
    const b = uniqueSheetName(long, used);
    const c = uniqueSheetName('SUMMARY', used);
    expect(new Set([a, b, c.toLowerCase()]).size).toBe(3);
    expect(b.length).toBeLessThanOrEqual(31);
    expect(b.endsWith('_2')).toBe(true);
    expect(c.toLowerCase()).not.toBe('summary');
  });

  it('falls back for empty names and the reserved "History"', () => {
    const used = new Set<string>();
    expect(uniqueSheetName('  ', used)).toBe('Property');
    expect(uniqueSheetName('History', used)).toBe('History_');
  });
});
