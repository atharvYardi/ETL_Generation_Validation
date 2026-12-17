import { describe, expect, it } from 'vitest';
import { tenantMatchKey } from '../../utils/tenant-name.helpers';
import { createTestRuntime, MemoryFileSystemBridge } from '../test-memory-fs';
import { clearResidentFilterData, clearResidentValidation, runResidentValidation } from './resident.macro';

describe('resident.macro', () => {
  it('clearResidentFilterData clears Filter path cells', () => {
    const runtime = createTestRuntime({
      Filter: [...Array(10).fill([]), [], [], [], [], [], [], [], [], [], ['path11', null, null, null, null, null, null, null, null, null, 'pathL']],
    });
    runtime.getSheet('Filter').set(11, 4, 'rent');
    runtime.getSheet('Filter').set(14, 4, 'active');
    runtime.getSheet('Filter').set(11, 12, 'voy');
    clearResidentFilterData(runtime);
    const ws = runtime.getSheet('Filter');
    expect(ws.get(11, 4)).toBe('');
    expect(ws.get(14, 4)).toBe('');
    expect(ws.get(11, 12)).toBe('');
  });

  it('runResidentValidation loads rent roll and voyager rows', () => {
    const fs = new MemoryFileSystemBridge();
    fs.register({
      filePath: 'C:/rent.xlsx',
      sheets: {
        Sheet1: [
          ['Unit', 'Tenant', 'Move In'],
          ['101', 'Smith, John', '2024-01-01'],
        ],
      },
    });
    fs.register({
      filePath: 'C:/voy.xlsx',
      sheets: {
        Sheet1: [
          ['x'],
          ['Prop A'],
          ['Unit', 'Resident', 'Move In'],
          ['', ''],
          ['101', 'Smith, John', '2024-01-01'],
        ],
      },
    });
    const runtime = createTestRuntime(
      {
        Filter: (() => {
          const rows: unknown[][] = [];
          for (let i = 0; i < 20; i++) {
            rows.push([]);
          }
          rows[10] = Array(20).fill(null);
          rows[10][3] = 'C:/rent.xlsx';
          rows[10][11] = 'C:/voy.xlsx';
          return rows;
        })(),
        Config: (() => {
          const rows: unknown[][] = [];
          for (let i = 0; i < 20; i++) {
            rows.push([]);
          }
          rows[2] = [null, 'Unit', 'Unit'];
          rows[3] = [null, 'Tenant', 'Tenant'];
          rows[4] = [null, 'Move In', 'Move In'];
          return rows;
        })(),
        Resident: Array.from({ length: 20 }, () => []),
      },
      fs,
    );
    runResidentValidation(runtime);
    const ws = runtime.getSheet('Resident');
    expect(ws.getCol(7, 'K')).toBe('101');
    expect(tenantMatchKey(String(ws.getCol(7, 'L') ?? ''))).toBe(tenantMatchKey('JOHN SMITH'));
    expect(ws.getCol(7, 'S')).toBe('101');
  });

  it('clearResidentValidation clears row 7 source columns', () => {
    const runtime = createTestRuntime({
      Resident: (() => {
        const rows: unknown[][] = Array.from({ length: 10 }, () => []);
        rows[6] = Array(25).fill(null);
        rows[6][10] = '101';
        return rows;
      })(),
    });
    clearResidentValidation(runtime, false);
    expect(runtime.getSheet('Resident').getCol(7, 'K')).toBeNull();
  });
});
