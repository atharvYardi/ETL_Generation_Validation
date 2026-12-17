import { describe, expect, it } from 'vitest';
import { SourceBook } from './source-book';
import { pickBestWorksheet, sheetNameScore } from './workbook-sheet-picker';

describe('workbook-sheet-picker', () => {
  it('prefers higher score and more data rows on a tie', () => {
    const book = SourceBook.fromAoas('wb.xlsx', {
      Index: [['title']],
      Data: [['Unit Number', 'Name'], ['101', 'A'], ['102', 'B'], ['103', 'C']],
      Other: [['Name'], ['X']],
    });
    const picked = pickBestWorksheet(book, (g, sheetName) => {
      const hasUnit = g.text(1, 1).toLowerCase().includes('unit');
      if (!hasUnit) return null;
      const dataRows = sheetName === 'Data' ? 3 : 1;
      const score = sheetName === 'Data' ? 50 : 40;
      return { score, dataRows, detail: sheetName };
    });
    expect(picked?.sheetName).toBe('Data');
  });

  it('sheetNameScore boosts and penalizes tab titles', () => {
    expect(sheetNameScore('Totals by Resident', { bonus: [/totals by resident/] })).toBeGreaterThan(0);
    expect(sheetNameScore('Index', { penalty: [/^index$/i] })).toBeLessThan(0);
  });
});