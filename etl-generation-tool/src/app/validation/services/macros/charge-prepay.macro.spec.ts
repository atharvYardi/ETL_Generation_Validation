import { describe, expect, it } from 'vitest';
import {
  amountsMatchForValidation,
  parseAmountPreserveSign,
  tenantNamesMatchFuzzy,
} from '../../utils/charge-prepay.helpers';
import {
  chargePrepayTenantsMatch,
  compareChargePrepay,
  normalizeChargePrepayUnitKey,
} from '../../utils/charge-prepay.compare';
import { WorksheetAdapter } from '../../utils/worksheet-adapter';
import { createTestRuntime, MemoryFileSystemBridge } from '../test-memory-fs';
import { clearChrgPrepayFilterData, importChargeAndPrepay } from './charge-prepay.macro';

describe('charge-prepay.macro', () => {
  it('parseAmountPreserveSign handles accounting negatives', () => {
    expect(parseAmountPreserveSign('(100.00)')).toBe(-100);
    expect(parseAmountPreserveSign('50')).toBe(50);
  });

  it('tenantNamesMatchFuzzy matches first name after comma', () => {
    expect(tenantNamesMatchFuzzy('Smith, John A', 'Smith, John')).toBe(true);
    expect(amountsMatchForValidation(100, 100)).toBe(true);
  });

  it('normalises units, names and compares grouped charges with exact remarks', () => {
    expect(normalizeChargePrepayUnitKey('03')).toBe(normalizeChargePrepayUnitKey(' 3 '));
    expect(normalizeChargePrepayUnitKey('A-03')).toBe('A-3');
    expect(chargePrepayTenantsMatch('Garcia Flores, Maria', 'maria  GARCIA FLORES')).toBe(true);
    expect(chargePrepayTenantsMatch("O'Brien, José", 'Jose Obrien')).toBe(true);

    const cfg = WorksheetAdapter.fromMatrix(
      'Config',
      Array.from({ length: 12 }, (_, i) =>
        i === 4 ? [...Array(12).fill(null), 'Late Charge', null, 'late'] : [],
      ),
    );
    const rows: (string | number | null)[][] = Array.from({ length: 12 }, () => []);
    // r7: matches despite 3 vs 03; r8 + r9: two late charges (53 + 20) vs one Voyager 73; r10: wrong amount; r11: no Voyager.
    const put = (r: number, src: (string | number)[], voy?: (string | number)[]): void => {
      const row: (string | number | null)[] = Array(18).fill(null);
      src.forEach((v, i) => (row[7 + i] = v));
      voy?.forEach((v, i) => (row[12 + i] = v));
      rows[r - 1] = row;
    };
    put(7, ['3', 'Monzalvo, Zariel (21540R)', 'Rent', 500], ['03', 'Zariel Monzalvo', 'T1', 'rent', 500]);
    put(8, ['4', 'Sandoval, Ana', 'Late Charge', 53], ['04', 'Sandoval, Ana', 'T2', 'late', 73]);
    put(9, ['4', 'Sandoval, Ana', 'Late Charge', 20]);
    put(10, ['5', 'Lopez, Jo', 'Rent', 100], ['05', 'Lopez, Jo', 'T3', 'rent', 90]);
    put(11, ['6', 'Nobody, No', 'Rent', 100]);
    const ws = WorksheetAdapter.fromMatrix('Charge & Prepay', rows);
    const out = compareChargePrepay(ws, cfg);
    const by = new Map(out.source.map((s) => [s.row, s]));
    expect(by.get(7)?.remark).toBe('');
    expect(by.get(8)?.amountOk).toBe(true);
    expect(by.get(9)?.amountOk).toBe(true);
    expect(by.get(10)?.remark).toContain('Amount mismatch');
    expect(by.get(11)?.remark).toContain('Missing in Voyager');
    // The Voyager line of the amount mismatch (row 10) is flagged on its own side as well.
    expect(out.voyagerOnly.map((v) => v.row)).toEqual([10]);
    expect(out.discrepancies).toBe(3);
  });

  it('accepts LATEFEE for Late Charge, ignores formatting and sums split Voyager lines', () => {
    const cfg = WorksheetAdapter.fromMatrix(
      'Config',
      Array.from({ length: 14 }, (_, i) => {
        if (i === 4) {
          return [...Array(12).fill(null), 'Late Charge', null, 'late'];
        }
        if (i === 5) {
          return [...Array(12).fill(null), 'Unapplied Payment', null, 'Prepay'];
        }
        return [];
      }),
    );
    const rows: (string | number | null)[][] = Array.from({ length: 14 }, () => []);
    const put = (r: number, src: (string | number)[], voy?: (string | number)[]): void => {
      const row: (string | number | null)[] = Array(18).fill(null);
      src.forEach((v, i) => (row[7 + i] = v));
      voy?.forEach((v, i) => (row[12 + i] = v));
      rows[r - 1] = row;
    };
    // Source amounts as text with accounting negatives / thousands separators.
    put(7, ['11', 'Jedynak Lopez, Anelle (2459)', 'Late Charge', '60.00'], ['11', 'Jedynak Lopez, Anelle', 't1', 'LATEFEE', 60]);
    put(8, ['14', 'Rivera-Hernandez, Juan (224854)', 'Unapplied Payment', '(516.00)'], ['14', 'Rivera-Hernandez, Juan', 't2', 'Prepay', -516]);
    put(9, ['4', 'Monzalvo, Zuriel', 'Rent', '1,377.78'], ['4', 'Monzalvo, Zuriel', 't3', 'RENT', 211.78]);
    put(10, ['4', 'Monzalvo, Zuriel', 'Rent'], ['4', 'Monzalvo, Zuriel', 't3', 'RENT', 1166]);
    const ws = WorksheetAdapter.fromMatrix('Charge & Prepay', rows);
    const out = compareChargePrepay(ws, cfg);
    const by = new Map(out.source.map((s) => [s.row, s]));
    expect(by.get(7)?.chargeOk).toBe(true);
    expect(by.get(7)?.amountOk).toBe(true);
    expect(by.get(8)?.amountOk).toBe(true);
    expect(by.get(9)?.amountOk).toBe(true);
    expect(out.trace.find((t) => t['Source Unit'] === '11')?.['Validation Result']).toBe('TRUE');
  });

  it('clearChrgPrepayFilterData clears D29 and L29', () => {
    const runtime = createTestRuntime({ Filter: Array.from({ length: 30 }, () => []) });
    runtime.getSheet('Filter').set(29, 4, 'src');
    runtime.getSheet('Filter').set(29, 12, 'voy');
    clearChrgPrepayFilterData(runtime);
    expect(runtime.getSheet('Filter').get(29, 4)).toBe('');
    expect(runtime.getSheet('Filter').get(29, 12)).toBe('');
  });

  it('importChargeAndPrepay loads source rows into H:K', () => {
    const fs = new MemoryFileSystemBridge();
    fs.register({
      filePath: 'C:/ar.xlsx',
      sheets: {
        Data: [
          ['Unit', 'Tenant', 'Charge', 'Amount'],
          ['101', 'Smith, John', 'RENT', 250],
        ],
      },
    });
    const runtime = createTestRuntime(
      {
        Filter: (() => {
          const rows = Array.from({ length: 30 }, () => []);
          rows[28] = [];
          rows[28][3] = 'C:/ar.xlsx';
          return rows;
        })(),
        Config: (() => {
          const rows = Array.from({ length: 45 }, () => []);
          rows[37] = [null, 'Unit'];
          rows[38] = [null, 'Tenant'];
          rows[39] = [null, 'Charge'];
          rows[40] = [null, 'Amount'];
          return rows;
        })(),
        'Charge & Prepay': Array.from({ length: 20 }, () => []),
      },
      fs,
    );
    importChargeAndPrepay(runtime);
    const ws = runtime.getSheet('Charge & Prepay');
    expect(ws.getCol(7, 'H')).toBe('101');
    expect(ws.getCol(7, 'J')).toBe('RENT');
    expect(Number(ws.getCol(7, 'K'))).toBe(250);
    expect(ws.getCol(7, 'A')).toBe('101');
  });
});
