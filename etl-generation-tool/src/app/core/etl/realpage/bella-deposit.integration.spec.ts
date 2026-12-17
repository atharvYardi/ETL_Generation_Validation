import { describe, expect, it } from 'vitest';
import { existsSync, readFileSync } from 'node:fs';
import { SourceBook } from '../source-book';
import { buildFinDepositsRealPage } from './security-deposit.realpage';

const DEPOSIT_AUDIT =
  'c:/OneDrive/OneDrive - Yardi Systems, Inc/Implementation/Lockwood/Validation/RP/RA management/Bella/Bella Vista_Resident+Deposit+Audit+by+Fiscal+Period_11.16.26.xlsx';

describe('Bella Resident Deposit Audit (integration)', () => {
  it('reads Totals by Resident and generates deposit rows', { skip: !existsSync(DEPOSIT_AUDIT) }, () => {
    const nodeBuf = readFileSync(DEPOSIT_AUDIT);
    const buf = nodeBuf.buffer.slice(nodeBuf.byteOffset, nodeBuf.byteOffset + nodeBuf.byteLength);
    const book = Object.assign(
      SourceBook.fromBuffer('Bella Vista_Resident+Deposit+Audit+by+Fiscal+Period_11.16.26.xlsx', buf, 'all'),
      { role: 'deposit' },
    );
    const r = buildFinDepositsRealPage([book], {
      lookup: null,
      options: {
        source: 'realpage',
        values: { postMonth: '1/1/2027', propertyCode: '50000005' },
      },
    });
    expect(r.tables[0].rows.length).toBeGreaterThan(0);
  });
});