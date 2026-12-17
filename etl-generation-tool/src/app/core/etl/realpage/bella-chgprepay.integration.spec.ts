import { describe, expect, it } from 'vitest';
import { existsSync, readFileSync } from 'node:fs';
import { SourceBook } from '../source-book';
import { buildChargesPrepayRealPage } from './charges-prepay.realpage';

const DELINQUENT =
  'c:/OneDrive/OneDrive - Yardi Systems, Inc/Implementation/Lockwood/Validation/RP/RA management/Bella/Bella Vista_Delinquent+and+Prepaid+-+Excel_11.16.26.xls';
const DEPOSIT_AUDIT =
  'c:/OneDrive/OneDrive - Yardi Systems, Inc/Implementation/Lockwood/Validation/RP/RA management/Bella/Bella Vista_Resident+Deposit+Audit+by+Fiscal+Period_11.16.26.xlsx';

describe('Bella Vista RealPage sources (integration)', () => {
  it('Delinquent and Prepaid generates charge/prepay rows', { skip: !existsSync(DELINQUENT) }, () => {
    const nodeBuf = readFileSync(DELINQUENT);
    const buf = nodeBuf.buffer.slice(nodeBuf.byteOffset, nodeBuf.byteOffset + nodeBuf.byteLength);
    const book = Object.assign(SourceBook.fromBuffer('Bella Vista_Delinquent+and+Prepaid+-+Excel_11.16.26.xls', buf, 'all'), { role: 'aging' });
    const r = buildChargesPrepayRealPage([book], {
      lookup: null,
      options: {
        source: 'realpage',
        values: { goLiveDate: '2026-12-11', propertyCode: '50000005' },
        coa: [{ source: 'RENT', voyager: 'rent', description: 'Rent', subsidy: '', suspense: '' }],
      },
    });
    expect(r.issues.filter((i) => i.column === 'PROPERTY')).toHaveLength(0);
    expect(r.tables[0].rows.length).toBeGreaterThan(0);
  });

  it('Deposit Audit used as aging reports the wrong report type', { skip: !existsSync(DEPOSIT_AUDIT) }, () => {
    const nodeBuf = readFileSync(DEPOSIT_AUDIT);
    const buf = nodeBuf.buffer.slice(nodeBuf.byteOffset, nodeBuf.byteOffset + nodeBuf.byteLength);
    const book = Object.assign(
      SourceBook.fromBuffer('Bella Vista_Resident+Deposit+Audit+by+Fiscal+Period_11.16.26.xlsx', buf, 'all'),
      { role: 'aging' },
    );
    const r = buildChargesPrepayRealPage([book], {
      lookup: null,
      options: { source: 'realpage', values: { goLiveDate: '2026-12-11', propertyCode: '50000005' }, coa: [] },
    });
    expect(r.tables[0].rows).toHaveLength(0);
    expect(r.issues.some((i) => i.message.includes('Resident Deposit Audit'))).toBe(true);
  });
});