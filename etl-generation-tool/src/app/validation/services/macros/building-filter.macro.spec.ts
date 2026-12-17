import fs from 'node:fs';
import { describe, expect, it } from 'vitest';
import {
  lookupVoyagerSourceRow,
  matchSourceVsVoyagerBuilding,
  overallRowMatchStatus,
  pullBuildingDataFromFolder,
} from './building-filter.macro';
import { BrowserFileSystemBridge } from '../browser-file-system-bridge';
import { createTestRuntime } from '../test-memory-fs';
import { cleanTrim } from '../../utils/excel-common';

const BOSTON_POST_COMPLIANCE =
  'c:\\OneDrive\\OneDrive - Yardi Systems, Inc\\Implementation\\Lockwood\\Validation\\Boston Post\\Compliance\\Property & Compliance Country Club Apartments.xlsx';
const BOSTON_POST_VOYAGER =
  'c:\\OneDrive\\OneDrive - Yardi Systems, Inc\\Implementation\\Lockwood\\Validation\\Boston Post\\building\\AffordableBuildingInformation10_13_2026_b09.xlsx';

describe('building-filter.macro', () => {
  it('lookupVoyagerSourceRow falls back to building when property code is 0', () => {
    const dict = new Map<string, number>([['b09|1', 7]]);
    expect(lookupVoyagerSourceRow(dict, '0', '1')?.matchedKey).toBe('b09|1');
    expect(lookupVoyagerSourceRow(dict, 'b09', '1')?.matchedKey).toBe('b09|1');
    expect(lookupVoyagerSourceRow(dict, '0', '2')).toBeNull();
  });

  it('matchSourceVsVoyagerBuilding updates property match when source code is corrected', () => {
    const runtime = createTestRuntime({
      Building: [...Array(6).fill([]), ['0', 'b51', null]],
    });
    const ws = runtime.getSheet('Building');
    matchSourceVsVoyagerBuilding(runtime);
    expect(ws.getCol(7, 'C')).toBe(false);
    ws.setCol(7, 'A', 'b51');
    matchSourceVsVoyagerBuilding(runtime);
    expect(ws.getCol(7, 'C')).toBe(true);
  });

  it('matchSourceVsVoyagerBuilding marks equal source/voyager cells true', () => {
    const runtime = createTestRuntime({
      Building: [
        ...Array(6).fill([]),
        ['PROP1', 'PROP1', null, 'BLDG1', 'BLDG1'],
      ],
    });
    matchSourceVsVoyagerBuilding(runtime);
    const ws = runtime.getSheet('Building');
    expect(ws.getCol(7, 'C')).toBe(true);
    expect(ws.getCol(7, 'F')).toBe(true);
  });

  it('overallRowMatchStatus writes YES when all match columns are true', () => {
    const runtime = createTestRuntime({ Building: [...Array(6).fill([]), ['PROP1']] });
    const ws = runtime.getSheet('Building');
    for (const col of ['C', 'F', 'I', 'L', 'O', 'R', 'U', 'X', 'AA', 'AD']) {
      ws.setCol(7, col, true);
    }
    overallRowMatchStatus(runtime);
    expect(ws.getCol(7, 'AE')).toBe('YES');
  });

  it.skipIf(!fs.existsSync(BOSTON_POST_COMPLIANCE) || !fs.existsSync(BOSTON_POST_VOYAGER))(
    'pullBuildingDataFromFolder matches Country Club compliance to b09 Voyager report',
    async () => {
      const folderBase = 'virtual/Main_Filter/8D/';
      const voyagerPath = 'virtual/Main_Filter/8L/AffordableBuildingInformation10_13_2026_b09.xlsx';
      const fsBridge = new BrowserFileSystemBridge();
      const complianceFile = new File(
        [fs.readFileSync(BOSTON_POST_COMPLIANCE)],
        'Property & Compliance Country Club Apartments.xlsx',
      );
      const voyagerFile = new File(
        [fs.readFileSync(BOSTON_POST_VOYAGER)],
        'AffordableBuildingInformation10_13_2026_b09.xlsx',
      );
      await fsBridge.registerFilesInFolder(folderBase, [complianceFile]);
      await fsBridge.registerFile(voyagerPath, voyagerFile);

      const runtime = createTestRuntime(
        {
          Main_Filter: Array.from({ length: 8 }, () => []),
          Building: Array.from({ length: 6 }, () => []),
        },
        fsBridge as unknown as import('../test-memory-fs').MemoryFileSystemBridge,
      );
      runtime.getSheet('Main_Filter').setMergedRowValues(8, 'D', 'J', folderBase);
      runtime.getSheet('Main_Filter').setMergedRowValues(8, 'L', 'R', voyagerPath);

      pullBuildingDataFromFolder(runtime);

      const ws = runtime.getSheet('Building');
      expect(cleanTrim(String(ws.getCol(7, 'D') ?? ''))).toBe('1');
      expect(cleanTrim(String(ws.getCol(7, 'E') ?? ''))).toBe('1');
      expect(cleanTrim(String(ws.getCol(7, 'B') ?? ''))).toBe('b09');
      expect(ws.getCol(7, 'F')).toBe(true);
      // Building Info property formula is 0 when Property Control B3 is blank → property check fails until filled in Excel.
      expect(ws.getCol(7, 'C')).toBe(false);
    },
  );
});
