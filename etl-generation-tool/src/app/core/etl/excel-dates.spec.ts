import { describe, expect, it } from 'vitest';
import * as XLSX from 'xlsx';
import { cleanNumber, dateToSerial, formatMdy, parseVbaDateString, serialToDate, utcDate } from './excel-dates';
import { SourceBook } from './source-book';
import { writeWorkbook } from '../export/xlsx-writer';

describe('numbers as Excel keeps them', () => {
  it('drops floating-point noise but keeps every real digit', () => {
    expect(cleanNumber(3427.7000000000003)).toBe(3427.7);
    expect(cleanNumber(0.1 + 0.2)).toBe(0.3);
    expect(cleanNumber(211.78)).toBe(211.78);
    expect(cleanNumber(12)).toBe(12);
    expect(cleanNumber(-34.5)).toBe(-34.5);
    expect(String(cleanNumber(3427.7000000000003))).toBe('3427.7');
  });

  it('a source cell holding 3427.7000000000003 is read as 3427.7', () => {
    const book = SourceBook.fromAoas('x.xlsx', { Sheet1: [[3427.7000000000003, 'a']] });
    expect(book.firstSheet()!.value(1, 1)).toBe(3427.7);
  });
});

describe('Excel dates', () => {
  it('serial conversion round trips, including the 1900 leap-year quirk', () => {
    expect(formatMdy(serialToDate(44927))).toBe('1/1/2023');
    expect(formatMdy(serialToDate(1))).toBe('1/1/1900');
    expect(formatMdy(serialToDate(59))).toBe('2/28/1900');
    expect(formatMdy(serialToDate(61))).toBe('3/1/1900');
    for (const s of [1, 59, 61, 36526, 44927, 46000]) expect(dateToSerial(serialToDate(s))).toBe(s);
    expect(dateToSerial(utcDate(1900, 1, 1))).toBe(1);
  });

  it('parses the date strings VBA IsDate accepts and rejects the rest', () => {
    expect(formatMdy(parseVbaDateString('1/5/2020')!)).toBe('1/5/2020');
    expect(formatMdy(parseVbaDateString('2020-03-09')!)).toBe('3/9/2020');
    expect(formatMdy(parseVbaDateString('6-12-2008')!)).toBe('6/12/2008'); // dashes in, slashes out
    expect(formatMdy(parseVbaDateString('March 9, 2020')!)).toBe('3/9/2020');
    expect(parseVbaDateString('13/45/2020')).toBeNull();
    expect(parseVbaDateString('2019')).toBeNull();
    expect(parseVbaDateString('abc')).toBeNull();
  });

  it('date cells survive write -> read as the same calendar day, in any time zone', () => {
    const buf = writeWorkbook([{ name: 'S', aoa: [[utcDate(2023, 1, 1), utcDate(1900, 1, 1)]] }]);
    const book = SourceBook.fromBuffer('x.xlsx', buf);
    const g = book.firstSheet()!;
    expect(formatMdy(g.value(1, 1) as Date)).toBe('1/1/2023');
    expect(formatMdy(g.value(1, 2) as Date)).toBe('1/1/1900');
    expect(XLSX.SSF.is_date('mm-dd-yy')).toBe(true);
  });
});
