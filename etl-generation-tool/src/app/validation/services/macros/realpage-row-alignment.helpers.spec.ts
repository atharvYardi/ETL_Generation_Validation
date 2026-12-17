import { describe, expect, it } from 'vitest';
import { createTestRuntime } from '../test-memory-fs';
import { alignRealPageResidentRows, alignRealPageRoommateRows } from './realpage-row-alignment.helpers';

function sheetWith(cells: Record<string, unknown>, name: string) {
  const runtime = createTestRuntime({ [name]: Array.from({ length: 6 }, () => []) });
  const ws = runtime.getSheet(name);
  for (const [addr, value] of Object.entries(cells)) {
    const m = /^([A-Z]+)(\d+)$/.exec(addr)!;
    ws.setCol(Number(m[2]), m[1], value as never);
  }
  return ws;
}

describe('realpage row alignment', () => {
  it('puts a unit\'s source and Voyager resident on one row, sorted by unit, source-only then Voyager-only last', () => {
    const ws = sheetWith(
      {
        K7: '10', L7: 'Smith John',
        K8: '2', L8: 'Doe Jane',
        K9: '5', L9: 'Only Source',
        S7: '2', T7: 'Doe Jane',
        S8: '10', T8: 'Smith John',
        S9: '99', T9: 'Only Voyager',
      },
      'Resident',
    );
    alignRealPageResidentRows(ws);

    expect([ws.getCol(7, 'K'), ws.getCol(7, 'S')]).toEqual(['2', '2']);
    expect([ws.getCol(8, 'K'), ws.getCol(8, 'S')]).toEqual(['10', '10']);
    expect([ws.getCol(9, 'K'), ws.getCol(9, 'S')]).toEqual(['5', null]);
    expect([ws.getCol(10, 'K'), ws.getCol(10, 'S')]).toEqual([null, '99']);
  });

  it('keeps the same Voyager resident first in a unit and shows a name mismatch side by side', () => {
    const ws = sheetWith(
      { K7: '1', L7: 'Alpha One', S7: '1', T7: 'Beta Two' },
      'Resident',
    );
    alignRealPageResidentRows(ws);
    expect([ws.getCol(7, 'L'), ws.getCol(7, 'T')]).toEqual(['Alpha One', 'Beta Two']);
  });

  it('pairs roommates by the unit+name key and rebuilds the key columns', () => {
    const ws = sheetWith(
      {
        H7: '2', I7: 'HEAD B', J7: 'KID B',
        H8: '1', I8: 'HEAD A', J8: 'KID A',
        N7: '1', O7: 'HEAD A', P7: 'KID A',
        N8: '3', O8: 'HEAD C', P8: 'KID C',
      },
      'Roommate',
    );
    alignRealPageRoommateRows(ws);

    expect([ws.getCol(7, 'H'), ws.getCol(7, 'N')]).toEqual(['1', '1']);
    expect(ws.getCol(7, 'A')).toBe('1KID A');
    expect(ws.getCol(7, 'M')).toBe('1KID A');
    expect([ws.getCol(8, 'H'), ws.getCol(8, 'N')]).toEqual(['2', null]);
    expect([ws.getCol(9, 'H'), ws.getCol(9, 'N')]).toEqual([null, '3']);
  });
});
