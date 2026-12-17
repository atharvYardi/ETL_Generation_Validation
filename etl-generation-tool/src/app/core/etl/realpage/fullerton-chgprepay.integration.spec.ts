import { describe, expect, it } from 'vitest';
import { existsSync, readFileSync } from 'node:fs';
import { SourceBook } from '../source-book';
import {
  buildChargesPrepayRealPage,
  findOneSiteChgPrepayLayout,
  readChgPrepayColumns,
  resolveChgPrepayMatch,
} from './charges-prepay.realpage';
import { trimmedText } from './realpage-utils';

const FULLERTON =
  'c:/OneDrive/OneDrive - Yardi Systems, Inc/Implementation/Lockwood/Validation/RP/RA management/Fullerton Delinquent+and+Prepaid 9-18.xls';

describe('Fullerton Delinquent+Prepaid workbook (integration)', () => {
  it('detects OneSite layout and generates rows', { skip: !existsSync(FULLERTON) }, () => {
    const nodeBuf = readFileSync(FULLERTON);
    const buf = nodeBuf.buffer.slice(nodeBuf.byteOffset, nodeBuf.byteOffset + nodeBuf.byteLength);
    const book = Object.assign(SourceBook.fromBuffer('Fullerton Delinquent+and+Prepaid 9-18.xls', buf, 'first'), { role: 'aging' });
    const g = book.firstSheet()!;
    // eslint-disable-next-line no-console
    console.log('maxRow', g.maxRow, 'r19c1', JSON.stringify(trimmedText(g, 19, 1)), 'r19c18', JSON.stringify(trimmedText(g, 19, 18)));
    const cols = readChgPrepayColumns({ lookup: null, options: { values: {} } });
    expect(findOneSiteChgPrepayLayout(g)).not.toBeNull();
    expect(resolveChgPrepayMatch(g, cols)).not.toBeNull();
    const r = buildChargesPrepayRealPage([book], {
      lookup: null,
      options: {
        source: 'realpage',
        values: { goLiveDate: '2026-12-11', propertyCode: '20000017' },
        coa: [{ source: 'RENT', voyager: 'rent', description: 'Rent', subsidy: '', suspense: '' }],
      },
    });
    expect(r.issues.filter((i) => i.column === 'PROPERTY')).toHaveLength(0);
    expect(r.tables[0].rows.length).toBeGreaterThan(0);
  });
});