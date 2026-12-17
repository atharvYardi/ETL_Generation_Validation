import fs from 'node:fs';
import { describe, expect, it } from 'vitest';
import { colLetterToIndex } from '../../utils/excel-common';
import { WorksheetAdapter } from '../../utils/worksheet-adapter';
import { BrowserFileSystemBridge } from '../browser-file-system-bridge';
import { WorkbookRuntime } from '../workbook-runtime';
import { runBostonPostResidentValidation } from './resident-bostonpost.macro';

const BASE =
  'c:\\OneDrive\\OneDrive - Yardi Systems, Inc\\Implementation\\Lockwood\\Validation\\Boston Post';

const RENT_ROLL = `${BASE}\\rentroll\\b09 country club apartments_community rent roll.xls`;
const ACTIVE_RES = `${BASE}\\active resindt report\\b09 country club apartments_allactiveresidents.xls`;
const VOYAGER = `${BASE}\\Resident dic\\ResidentDirectory10_13_2026_b09.xlsx`;

function loadTemplateRuntime(): WorkbookRuntime {
  const json = fs.readFileSync(
    'public/assets/validation/platforms/bostonpost/workbook-template.json',
    'utf8',
  );
  const sheets = JSON.parse(json) as Record<string, unknown[][]>;
  const map: Record<string, ReturnType<typeof WorksheetAdapter.fromMatrix>> = {};
  for (const [name, rows] of Object.entries(sheets)) {
    map[name] = WorksheetAdapter.fromMatrix(name, rows as never);
  }
  return WorkbookRuntime.fromSheetMap(map, { platformId: 'bostonpost' });
}

function toArrayBuffer(buf: Buffer): ArrayBuffer {
  return buf.buffer.slice(buf.byteOffset, buf.byteOffset + buf.byteLength);
}

describe('runBostonPostResidentValidation (Lockwood b09 fixtures)', () => {
  const fixturesReady =
    fs.existsSync(RENT_ROLL) && fs.existsSync(ACTIVE_RES) && fs.existsSync(VOYAGER);

  (fixturesReady ? it : it.skip)('populates source Move-In Date from rent roll MI/Vac Date', () => {
    const runtime = loadTemplateRuntime();
    const fsBridge = new BrowserFileSystemBridge();
    runtime.fs = fsBridge;

    const rrBuf = fs.readFileSync(RENT_ROLL);
    const arBuf = fs.readFileSync(ACTIVE_RES);
    const voyBuf = fs.readFileSync(VOYAGER);

    fsBridge.registerWorkbook(
      'virtual/rent.xls',
      WorkbookRuntime.loadExternalFromXlsxBuffer('virtual/rent.xls', toArrayBuffer(rrBuf)),
    );
    fsBridge.registerWorkbook(
      'virtual/active.xls',
      WorkbookRuntime.loadExternalFromXlsxBuffer('virtual/active.xls', toArrayBuffer(arBuf)),
    );
    fsBridge.registerWorkbook(
      'virtual/voy.xlsx',
      WorkbookRuntime.loadExternalFromXlsxBuffer('virtual/voy.xlsx', toArrayBuffer(voyBuf)),
    );

    const filter = runtime.getSheet('Filter');
    filter.setCol(11, 'D', 'virtual/rent.xls');
    filter.setCol(14, 'D', 'virtual/active.xls');
    filter.setCol(11, 'L', 'virtual/voy.xlsx');

    runBostonPostResidentValidation(runtime);

    const ws = runtime.getSheet('Resident');
    const moveIn = ws.get(7, colLetterToIndex('M'));
    expect(String(moveIn ?? '').trim()).not.toBe('');
    expect(String(moveIn).replace(/\s/g, '')).toContain('03/31/17');
    const homePhone = cleanTrim(String(ws.get(7, colLetterToIndex('O')) ?? ''));
    expect(homePhone).toContain('978-4600');
    expect(ws.get(7, colLetterToIndex('C'))).toBe(true);
  });
});

function cleanTrim(txt: unknown): string {
  return String(txt ?? '').trim();
}
