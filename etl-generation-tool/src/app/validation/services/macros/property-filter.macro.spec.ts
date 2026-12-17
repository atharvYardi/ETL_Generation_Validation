import { describe, expect, it } from 'vitest';
import {
  matchSourceVsVoyagerProperty,
  populatePropertyCodeKey,
  populatePropertySummary,
} from './property-filter.macro';
import { createTestRuntime } from '../test-memory-fs';

describe('property-filter.macro', () => {
  it('populatePropertyCodeKey copies column J to A from row 7', () => {
    const runtime = createTestRuntime({
      Property: [
        [],
        [],
        [],
        [],
        [],
        [],
        [null, null, null, null, null, null, null, null, null, 'P001'],
      ],
    });
    populatePropertyCodeKey(runtime);
    expect(runtime.getSheet('Property').getCol(7, 'A')).toBe('P001');
  });

  it('matchSourceVsVoyagerProperty marks matching voyager row YES', () => {
    const runtime = createTestRuntime({
      Property: [
        ...Array(6).fill([]),
        [
          'P001',
          null,
          null,
          null,
          null,
          null,
          null,
          null,
          null,
          'P001',
          'Name',
          'Addr',
          'City',
          'TX',
          '12345',
          null,
          'P001',
          'Name',
          'Addr',
          'City',
          'TX',
          '12345',
        ],
      ],
    });
    populatePropertyCodeKey(runtime);
    matchSourceVsVoyagerProperty(runtime);
    const ws = runtime.getSheet('Property');
    expect(ws.getCol(7, 'B')).toBe('TRUE');
    expect(ws.getCol(7, 'H')).toBe('YES');
  });

  it('populatePropertySummary writes distinct codes and counts', () => {
    const runtime = createTestRuntime({
      Property: [
        ...Array(6).fill([]),
        [null, null, null, null, null, null, null, null, null, 'A'],
        [null, null, null, null, null, null, null, null, null, 'B'],
        [null, null, null, null, null, null, null, null, null, 'A'],
        [null, null, null, null, null, null, null, null, null, null, null, null, null, null, null, null, 'V1'],
        [null, null, null, null, null, null, null, null, null, null, null, null, null, null, null, null, 'V2'],
      ],
    });
    populatePropertySummary(runtime);
    const ws = runtime.getSheet('Property');
    expect(String(ws.getCol(1, 'C'))).toContain('A');
    expect(ws.getCol(2, 'C')).toBe(2);
    expect(ws.getCol(3, 'C')).toBe(2);
  });
});
