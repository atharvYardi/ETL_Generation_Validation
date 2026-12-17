import fs from 'node:fs';
import { describe, expect, it } from 'vitest';
import {
  alignVoyagerRowsToSourceOrder,
  applyLeaseChargeSummary,
  dedupeBlankPlaceholderSourceRows,
  uniqueLeaseChargeCodesVbaOrder,
} from './lease-charges.helpers';
import { colLetterToIndex } from '../../utils/excel-common';
import { WorksheetAdapter } from '../../utils/worksheet-adapter';
import { BrowserFileSystemBridge } from '../browser-file-system-bridge';
import { WorkbookRuntime } from '../workbook-runtime';
import { createTestRuntime, MemoryFileSystemBridge } from '../test-memory-fs';
import { clearLcFilterData, runLeaseChargesValidation } from './lease-charges.macro';

const B09_BASE =
  'c:\\OneDrive\\OneDrive - Yardi Systems, Inc\\Implementation\\Lockwood\\Validation\\Boston Post';
const B09_RENT_ROLL = `${B09_BASE}\\rentroll\\b09 country club apartments_community rent roll.xls`;
const B09_VOYAGER = `${B09_BASE}\\voyager rent roll with lease charge\\RentRollwithLeaseCharges10_14_2026 b09.xlsx`;
const B09_MACRO_OUT = `${B09_BASE}\\voyager rent roll with lease charge\\validtion report by tool.xlsx`;

function loadBostonPostTemplateRuntime(): WorkbookRuntime {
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

function normBool(v: unknown): string {
  if (v === true || v === 'TRUE' || v === 'True' || v === 1) {
    return 'TRUE';
  }
  if (v === false || v === 'FALSE' || v === 'False' || v === 0) {
    return 'FALSE';
  }
  return String(v ?? '').trim().toUpperCase();
}

function normCell(v: unknown): string {
  if (v === null || v === undefined) {
    return '';
  }
  if (typeof v === 'number') {
    return String(v);
  }
  return String(v).trim();
}

describe('lease-charges.macro', () => {
  it('dedupeBlankPlaceholderSourceRows removes duplicate blank charge rows', () => {
    const ws = WorksheetAdapter.fromMatrix('Lease Charges', Array.from({ length: 12 }, () => []));
    ws.setCol(7, 'I', '101');
    ws.setCol(7, 'J', 'TENANT A');
    ws.setCol(7, 'K', '');
    ws.setCol(7, 'L', 0);
    ws.setCol(8, 'I', '101');
    ws.setCol(8, 'J', 'TENANT A');
    ws.setCol(8, 'K', '');
    ws.setCol(8, 'L', 0);
    const dest = dedupeBlankPlaceholderSourceRows(ws, 9);
    expect(dest).toBe(8);
    expect(ws.getCol(8, 'K')).toBeNull();
  });

  it('clearLcFilterData clears lease charge filter paths', () => {
    const runtime = createTestRuntime({ Filter: Array.from({ length: 25 }, () => []) });
    runtime.getSheet('Filter').set(20, 4, 'rr');
    runtime.getSheet('Filter').set(23, 4, 'ssn');
    runtime.getSheet('Filter').set(20, 12, 'voy');
    clearLcFilterData(runtime);
    const ws = runtime.getSheet('Filter');
    expect(ws.get(20, 4)).toBe('');
    expect(ws.get(23, 4)).toBe('');
    expect(ws.get(20, 12)).toBe('');
  });

  it('leaseChargeAmountIncluded treats formatted zero strings as excluded', async () => {
    const { leaseChargeAmountIncluded } = await import('./lease-charges.helpers');
    expect(leaseChargeAmountIncluded('0.00 ')).toBe(false);
    expect(leaseChargeAmountIncluded('1,166.00 ')).toBe(true);
  });

  it('alignVoyagerRowsToSourceOrder lines up N:Q with matching source row', () => {
    const ws = WorksheetAdapter.fromMatrix('Lease Charges', Array.from({ length: 15 }, () => []));
    ws.setCol(7, 'A', '2');
    ws.setCol(7, 'J', 'TENANT B');
    ws.setCol(7, 'K', 'Rent');
    ws.setCol(7, 'Z', 'RENT');
    ws.setCol(8, 'A', '1');
    ws.setCol(8, 'J', 'TENANT A');
    ws.setCol(8, 'K', 'Rent');
    ws.setCol(8, 'Z', 'RENT');
    ws.setCol(7, 'N', '1');
    ws.setCol(7, 'O', 'Tenant A');
    ws.setCol(7, 'P', 'RENT');
    ws.setCol(7, 'Q', 500);
    ws.setCol(8, 'N', '2');
    ws.setCol(8, 'O', 'Tenant B');
    ws.setCol(8, 'P', 'RENT');
    ws.setCol(8, 'Q', 600);
    alignVoyagerRowsToSourceOrder(ws, 8, 9, (u) => String(u));
    expect(ws.getCol(7, 'N')).toBe('2');
    expect(Number(ws.getCol(7, 'Q'))).toBe(600);
    expect(ws.getCol(8, 'N')).toBe('1');
    expect(Number(ws.getCol(8, 'Q'))).toBe(500);
  });

  it('uniqueLeaseChargeCodesVbaOrder follows VSTACK(P then Z) UNIQUE order', () => {
    const ws = WorksheetAdapter.fromMatrix('Lease Charges', Array.from({ length: 20 }, () => []));
    ws.setCol(7, 'P', 'Zeta');
    ws.setCol(7, 'Z', 'Alpha');
    ws.setCol(8, 'P', 'Beta');
    ws.setCol(8, 'Z', 'Beta');
    expect(uniqueLeaseChargeCodesVbaOrder(ws, 8)).toEqual(['Zeta', 'Beta', 'Alpha']);
  });

  it('applyLeaseChargeSummary computes T/U/V/W like macro formulas', () => {
    const ws = WorksheetAdapter.fromMatrix('Lease Charges', Array.from({ length: 20 }, () => []));
    ws.setCol(7, 'P', 'VOY');
    ws.setCol(7, 'Z', 'SRC');
    ws.setCol(7, 'L', 100);
    ws.setCol(7, 'Q', 40);
    ws.setCol(7, 'G', '50059 tenant remark');
    ws.setCol(8, 'P', 'VOY');
    ws.setCol(8, 'Z', 'SRC');
    ws.setCol(8, 'L', 50);
    ws.setCol(8, 'Q', 10);
    applyLeaseChargeSummary(ws);
    expect(ws.getCol(6, 'S')).toBe('VOY');
    expect(ws.getCol(7, 'S')).toBe('SRC');
    expect(Number(ws.getCol(6, 'V'))).toBe(50);
    expect(Number(ws.getCol(7, 'T'))).toBe(150);
    expect(Number(ws.getCol(7, 'U'))).toBe(50);
    expect(Number(ws.getCol(7, 'W'))).toBe(50);
  });

  it('runLeaseChargesValidation imports rent roll charge row', () => {
    const fs = new MemoryFileSystemBridge();
    fs.register({
      filePath: 'C:/rr.xlsx',
      sheets: {
        Sheet1: [
          ['Unit', 'Tenant', 'Rent'],
          ['101', 'Smith, John', 500],
        ],
      },
    });
    fs.register({
      filePath: 'C:/voy.xlsx',
      sheets: {
        Sheet1: [
          ['Prop'],
          ['Unit', 'Name', 'Charge', 'Amount'],
          ['101', 'JOHN SMITH', 'RENT', 500],
        ],
      },
    });
    const runtime = createTestRuntime(
      {
        Filter: (() => {
          const rows = Array.from({ length: 25 }, () => []);
          rows[19] = [];
          rows[19][3] = 'C:/rr.xlsx';
          rows[19][11] = 'C:/voy.xlsx';
          return rows;
        })(),
        Config: (() => {
          const rows = Array.from({ length: 40 }, () => []);
          rows[2] = [null, 'Unit'];
          rows[3] = [null, 'Tenant'];
          rows[20] = ['Rent', 'RENT', 'yes'];
          return rows;
        })(),
        'Lease Charges': Array.from({ length: 30 }, () => []),
      },
      fs,
    );
    runLeaseChargesValidation(runtime);
    const ws = runtime.getSheet('Lease Charges');
    expect(ws.getCol(7, 'I')).toBe('101');
    expect(ws.getCol(7, 'K')).toBe('Rent');
    expect(Number(ws.getCol(7, 'L'))).toBe(500);
  });

  const b09Ready =
    fs.existsSync(B09_RENT_ROLL) && fs.existsSync(B09_VOYAGER) && fs.existsSync(B09_MACRO_OUT);

  (b09Ready ? it : it.skip)(
    'Boston Post b09 matches macro tool Lease Charges output',
    () => {
      const runtime = loadBostonPostTemplateRuntime();
      const fsBridge = new BrowserFileSystemBridge();
      runtime.fs = fsBridge;

      fsBridge.registerWorkbook(
        'virtual/rent.xls',
        WorkbookRuntime.loadExternalFromXlsxBuffer(
          'virtual/rent.xls',
          toArrayBuffer(fs.readFileSync(B09_RENT_ROLL)),
        ),
      );
      fsBridge.registerWorkbook(
        'virtual/voy.xlsx',
        WorkbookRuntime.loadExternalFromXlsxBuffer(
          'virtual/voy.xlsx',
          toArrayBuffer(fs.readFileSync(B09_VOYAGER)),
        ),
      );

      const filter = runtime.getSheet('Filter');
      filter.setCol(20, 'D', 'virtual/rent.xls');
      filter.setCol(20, 'L', 'virtual/voy.xlsx');

      runLeaseChargesValidation(runtime);

      const expected = WorkbookRuntime.loadFromXlsxBuffer(
        toArrayBuffer(fs.readFileSync(B09_MACRO_OUT)),
      ).getSheet('Lease Charges');
      const actual = runtime.getSheet('Lease Charges');

      const lastMacroRow = expected.lastUsedRowInCol(colLetterToIndex('A'));
      const lastAppRow = actual.lastUsedRowInCol(colLetterToIndex('A'));
      expect(lastAppRow).toBe(lastMacroRow);

      const mismatches: string[] = [];
      for (let r = 7; r <= lastMacroRow; r++) {
        const cols: Array<[string, number]> = [
          ['A', colLetterToIndex('A')],
          ['J', colLetterToIndex('J')],
          ['K', colLetterToIndex('K')],
          ['L', colLetterToIndex('L')],
          ['F', colLetterToIndex('F')],
        ];
        for (const [label, c] of cols) {
          const exp = expected.get(r, c);
          const got = actual.get(r, c);
          const e = label === 'F' ? normBool(exp) : normCell(exp);
          const g = label === 'F' ? normBool(got) : normCell(got);
          if (label === 'F') {
            if (e !== g && !(e === 'NO' && g === 'FALSE') && !(e === 'YES' && g === 'TRUE')) {
              mismatches.push(`R${r} ${label} exp=${e} got=${g}`);
            }
          } else if (label === 'L') {
            if (Number(e) !== Number(g)) {
              mismatches.push(`R${r} ${label} exp=${e} got=${g}`);
            }
          } else if (e.localeCompare(g, undefined, { sensitivity: 'accent' }) !== 0) {
            mismatches.push(`R${r} ${label} exp=${e} got=${g}`);
          }
        }
        for (const letter of ['B', 'C', 'D', 'E'] as const) {
          const c = colLetterToIndex(letter);
          if (normBool(expected.get(r, c)) !== normBool(actual.get(r, c))) {
            mismatches.push(`R${r} ${letter} exp=${normBool(expected.get(r, c))} got=${normBool(actual.get(r, c))}`);
          }
        }
      }

      for (let sr = 6; sr <= 10; sr++) {
        for (const letter of ['S', 'T', 'U', 'V', 'W'] as const) {
          const c = colLetterToIndex(letter);
          const e = normCell(expected.get(sr, c));
          const g = normCell(actual.get(sr, c));
          if (letter === 'S') {
            if (e.localeCompare(g, undefined, { sensitivity: 'accent' }) !== 0) {
              mismatches.push(`Summary R${sr} ${letter} exp=${e} got=${g}`);
            }
          } else if (Number(e) !== Number(g)) {
            mismatches.push(`Summary R${sr} ${letter} exp=${e} got=${g}`);
          }
        }
      }

      expect(mismatches, mismatches.slice(0, 15).join('\n')).toEqual([]);
    },
  );
});
