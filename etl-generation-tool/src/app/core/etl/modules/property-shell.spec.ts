import { describe, expect, it } from 'vitest';
import * as XLSX from 'xlsx';
import { runModule } from '../etl-engine';
import { InputFile } from '../../models/etl.models';

type Cells = (string | number | null)[][];

const file = (name: string, role: string, sheets: Record<string, Cells>): InputFile => {
  const wb = XLSX.utils.book_new();
  for (const [n, aoa] of Object.entries(sheets)) XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(aoa), n);
  const buffer = XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer;
  return { name, buffer, role } as InputFile;
};

// "Property Shell Info": two title rows, header on row 3, numeric Yardi IDs.
const MATRIX = file('Property Shell Info.xlsx', 'matrix', {
  Sheet1: [
    ['Property Shell'],
    [],
    ['Yardi ID', 'Property Name', 'Street Address', 'City', 'State', 'Zip', 'Units'],
    [20000016, 'Other Place', '1 Main St', 'Chicago', 'IL', 60601, 10],
    [20000017, 'Fullerton Court Apartments', '2303 North Clybourn', 'Chicago', 'IL', 60614, 196],
  ],
});

const compliance = (
  b3: number | null,
  programs: { c50059?: boolean; tax?: boolean; home?: boolean },
  name = 'Fullerton Court - RA Management Property & Compliance.xlsx',
) =>
  file(name, 'compliance', {
    'Property Control': [[], [], [null, b3]],
    'Project Info': [[], ['Voyager Property Code', 'Management Vendor Code'], [b3, 'comman']],
    '50059': [[], ['PROPERTY CODE', '50059 PROJECT TYPE'], [b3, programs.c50059 ? 'Section 8' : null]],
    'Tax Credit': [[], ['Property Code', 'Tax Credit Project Name'], [b3, programs.tax ? 'FTE-11162' : null]],
    HOME: [[], ['Property Code', 'Total Number of HOME Units'], [b3, programs.home ? 12 : null]],
  });

describe('Property Shell Info matrix layout (Yardi ID)', () => {
  it('reads Yardi ID / Street Address / Zip and derives Affordable + Project_Type from the compliance workbook', () => {
    const r = runModule('property', [MATRIX, compliance(20000017, { c50059: true, tax: true })], undefined, { source: 'realpage' });
    const t = r.tables[0];
    const c = (h: string) => t.headers.indexOf(h);
    expect(r.issues.filter((i) => i.row === 0)).toEqual([]);
    expect(t.rows).toHaveLength(1);
    const row = t.rows[0];
    expect(String(row[c('Property_Code')])).toBe('20000017');
    expect(row[c('Addr1')]).toBe('Fullerton Court Apartments');
    expect(row[c('Addr2')]).toBe('2303 North Clybourn');
    expect(row[c('City')]).toBe('Chicago');
    expect(row[c('State')]).toBe('IL');
    expect(String(row[c('ZipCode')])).toBe('60614');
    expect(row[c('Affordable')]).toBe(1);
    expect(row[c('Project_Type')]).toBe('A,B');
  });

  it('a program sheet without data adds no project type; HOME adds D', () => {
    const r = runModule('property', [MATRIX, compliance(20000017, { home: true })], undefined, { source: 'realpage' });
    const t = r.tables[0];
    expect(t.rows[0][t.headers.indexOf('Project_Type')]).toBe('D');
  });

  it('without compliance workbooks every matrix row is generated with Affordable 0 and a log note', () => {
    const r = runModule('property', [MATRIX], undefined, { source: 'realpage' });
    const t = r.tables[0];
    expect(t.rows).toHaveLength(2);
    expect(t.rows.every((x) => x[t.headers.indexOf('Affordable')] === 0)).toBe(true);
    expect(r.log.some((l) => l.includes('Affordable is 0'))).toBe(true);
  });

  it('the other modules find the property code in the Yardi ID column by the workbook name', () => {
    const r = runModule('property-sources', [compliance(null, {}, 'Fullerton Court Apartments Property Compliance.xlsx'), MATRIX], undefined, {
      source: 'realpage',
    });
    expect(r.log.join('\n')).toContain('20000017');
  });
});
