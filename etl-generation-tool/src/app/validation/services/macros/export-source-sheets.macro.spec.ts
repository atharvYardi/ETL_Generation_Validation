import { describe, expect, it } from 'vitest';
import { createTestRuntime } from '../test-memory-fs';
import { exportSelectedSheetsFilter, exportSelectedSheetsMain } from './export-source-sheets.macro';

describe('export-source-sheets.macro', () => {
  it('returns error when nothing selected', async () => {
    const runtime = createTestRuntime({
      Filter: Array.from({ length: 10 }, () => []),
      Unit: Array.from({ length: 10 }, () => []),
    });
    const result = await exportSelectedSheetsFilter(runtime, {});
    expect(result.ok).toBe(false);
  });

  it('returns error for main export when nothing selected', async () => {
    const runtime = createTestRuntime({
      Main_Filter: Array.from({ length: 15 }, () => []),
      Property: Array.from({ length: 10 }, () => []),
    });
    const result = await exportSelectedSheetsMain(runtime, {});
    expect(result.ok).toBe(false);
  });

  it('returns xlsx blob when resident sheet has data', async () => {
    const runtime = createTestRuntime({
      Filter: Array.from({ length: 15 }, () => []),
      Resident: (() => {
        const rows = Array.from({ length: 10 }, () => []);
        rows[6] = Array(20).fill(null);
        rows[6][10] = '101';
        return rows;
      })(),
    });
    const result = await exportSelectedSheetsFilter(runtime, { resident: true });
    expect(result.ok).toBe(true);
    if (result.ok) {
      expect(result.blob.size).toBeGreaterThan(0);
    }
  });
});
