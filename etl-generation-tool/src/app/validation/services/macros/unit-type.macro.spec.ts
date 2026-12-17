import { describe, expect, it } from 'vitest';
import { clearUnitTypeFilterData, resolveSourcePropertyCode } from './unit-type.macro';
import { createTestRuntime } from '../test-memory-fs';
import { WorksheetAdapter } from '../../utils/worksheet-adapter';

describe('unit-type.macro', () => {
  it('resolveSourcePropertyCode uses Voyager code when Property Control is empty', () => {
    const pc = WorksheetAdapter.fromMatrix('Property Control', [[], [], ['label', '']]);
    expect(
      resolveSourcePropertyCode(pc, 'b09', ['b09_01A', 'b09_11A']),
    ).toBe('b09');
  });

  it('resolveSourcePropertyCode derives code from unit type keys when Voyager code missing', () => {
    const pc = WorksheetAdapter.fromMatrix('Property Control', [[], [], ['label', '0']]);
    expect(resolveSourcePropertyCode(pc, '', ['b09_01A'])).toBe('b09');
  });

  it('clearUnitTypeFilterData clears Main_Filter path cells', () => {
    const runtime = createTestRuntime({
      Main_Filter: [
        ...Array(10).fill([]),
        [null, null, null, 'matrix-path', null, null, null, null, null, null, null, 'voyager-path'],
        [],
        [],
        [null, null, null, 'compliance-folder'],
      ],
    });
    clearUnitTypeFilterData(runtime);
    const ws = runtime.getSheet('Main_Filter');
    expect(ws.getCol(11, 'D')).toBe('');
    expect(ws.getCol(14, 'D')).toBe('');
    expect(ws.getCol(11, 'L')).toBe('');
  });
});
