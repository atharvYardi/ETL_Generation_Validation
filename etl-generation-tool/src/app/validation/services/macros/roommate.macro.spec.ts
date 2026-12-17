import { describe, expect, it } from 'vitest';
import { createTestRuntime, MemoryFileSystemBridge } from '../test-memory-fs';
import { clearRoommateFilterData, runRoommateValidation } from './roommate.macro';

describe('roommate.macro', () => {
  it('clearRoommateFilterData clears D17 and L17 ranges', () => {
    const runtime = createTestRuntime({ Filter: Array.from({ length: 20 }, () => []) });
    runtime.getSheet('Filter').set(17, 4, 'src');
    runtime.getSheet('Filter').set(17, 12, 'voy');
    clearRoommateFilterData(runtime);
    expect(runtime.getSheet('Filter').get(17, 4)).toBe('');
    expect(runtime.getSheet('Filter').get(17, 12)).toBe('');
  });

  it('runRoommateValidation writes roommate source rows', () => {
    const fs = new MemoryFileSystemBridge();
    fs.register({
      filePath: 'C:/src.xlsx',
      sheets: {
        Sheet1: [
          ['Unit', 'First', 'Last', 'Move In', 'Relation', 'Status'],
          ['101', 'Jane', 'Doe', '2024-01-01', 'Roommate', 'Current Resident'],
          ['101', 'John', 'Doe', '2024-01-01', 'Head of Household', 'Current Resident'],
        ],
      },
    });
    fs.register({
      filePath: 'C:/voy.xlsx',
      sheets: {
        Sheet1: [
          ['Property=Test'],
          ['Unit', 'Resident', 'Roommate'],
          ['101', 'JOHN DOE', 'JANE DOE'],
        ],
      },
    });
    const runtime = createTestRuntime(
      {
        Filter: (() => {
          const rows = Array.from({ length: 20 }, () => []);
          rows[16] = [];
          rows[16][3] = 'C:/src.xlsx';
          rows[16][11] = 'C:/voy.xlsx';
          return rows;
        })(),
        Config: (() => {
          const rows = Array.from({ length: 20 }, () => []);
          rows[7] = [null, 'Unit'];
          rows[8] = [null, 'First'];
          rows[9] = [null, 'Last'];
          rows[10] = [null, 'Move In'];
          rows[15] = [null, 'Relation'];
          rows[16] = [null, 'Status'];
          return rows;
        })(),
        Roommate: Array.from({ length: 20 }, () => []),
      },
      fs,
    );
    runRoommateValidation(runtime);
    const ws = runtime.getSheet('Roommate');
    expect(ws.getCol(7, 'H')).toBe('101');
    expect(ws.getCol(7, 'J')).toBe('JANE DOE');
  });
});
