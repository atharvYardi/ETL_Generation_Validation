import { describe, expect, it } from 'vitest';
import * as XLSX from 'xlsx';
import { InputFile } from '../models/etl.models';
import { runModule } from './etl-engine';
import { suggestLayoutFromFiles } from './layout-template';
import { LayoutMapping, hasMappings, layoutToSheets, parseLayoutMapping, programTypesOf, suggestLayout } from './layout-mapping';
import { SourceBook } from './source-book';

type Cells = (string | number | null)[][];

const file = (name: string, role: string, sheets: Record<string, Cells>): InputFile => {
  const wb = XLSX.utils.book_new();
  for (const [n, aoa] of Object.entries(sheets)) XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(aoa), n);
  return { name, role, buffer: XLSX.write(wb, { type: 'array', bookType: 'xlsx' }) as ArrayBuffer };
};

/** A layout as the Layout Mapping page / an imported sheet would produce it. */
const layoutOf = (matrixCols: Cells, programs: Cells = [['h', 't']], compliance: Cells = [['s', 'c', 't']]): LayoutMapping =>
  parseLayoutMapping(
    SourceBook.fromAoas('layout.xlsx', {
      'Matrix Columns': [['Tool field', 'Header'], ...matrixCols],
      'Matrix Programs': programs,
      'Compliance Programs': compliance,
    }),
  ).layout;

// A client whose matrix uses entirely different headers.
const MATRIX = file('Client Matrix.xlsx', 'matrix', {
  Sheet1: [
    ['Client Code', 'Community', 'Street', 'Town', 'ST', 'Postal', 'Section 8 Flag', 'Credit Flag'],
    ['C-1', 'Alpha Court', '1 Main St', 'Austin', 'TX', 78701, 'Y', null],
    ['C-2', 'Beta Place', '2 Oak Ave', 'Dallas', 'TX', 75001, null, null],
  ],
});

const FIELDS: Cells = [
  ['Property Code', 'Client Code'],
  ['Property Name', 'Community'],
  ['Property Address', 'Street'],
  ['City', 'Town'],
  ['State', 'ST'],
  ['Zip', 'Postal'],
];

const compliance = (code: string, extra: Record<string, Cells> = {}) =>
  file(`${code} Compliance.xlsx`, 'compliance', {
    'Property Control': [[], [], [null, code]],
    ...extra,
  });

describe('Layout mapping', () => {
  it('parses the three sheets and reports mistakes without dropping the rest', () => {
    const book = SourceBook.fromAoas('m.xlsx', {
      'Matrix Columns': [['f', 'h'], ['Property Code', 'Client Code | Code'], ['Colour', 'x']],
      'Matrix Programs': [['h', 't'], ['Section 8 Flag', 'a'], ['Odd', 'Z']],
      'Compliance Programs': [['s', 'c', 't'], ['50059', '', 'A'], ['Tax Credit', 'Project Name', 'b']],
    });
    const { layout, problems } = parseLayoutMapping(book);
    expect(layout.matrix.code).toEqual(['Client Code', 'Code']);
    expect(layout.matrixPrograms).toEqual([{ header: 'Section 8 Flag', projectType: 'A' }]);
    expect(layout.compliance).toEqual([
      { sheet: '50059', column: '', projectType: 'A' },
      { sheet: 'Tax Credit', column: 'Project Name', projectType: 'B' },
    ]);
    expect(problems).toHaveLength(2);
  });

  it('Property ETL reads a matrix with the client headers and takes Affordable / Project_Type from its program columns', () => {
    const layout = layoutOf(FIELDS, [['h', 't'], ['Section 8 Flag', 'A'], ['Credit Flag', 'B']]);
    const r = runModule('property', [MATRIX], undefined, { layout });
    const t = r.tables[0];
    const c = (h: string) => t.headers.indexOf(h);
    expect(r.issues.filter((i) => i.row === 0)).toEqual([]);
    expect(t.rows).toHaveLength(2);
    expect(t.rows[0][c('Property_Code')]).toBe('C-1');
    expect(t.rows[0][c('Addr1')]).toBe('Alpha Court');
    expect(t.rows[0][c('Addr2')]).toBe('1 Main St');
    expect(t.rows[0][c('City')]).toBe('Austin');
    expect(t.rows[0][c('State')]).toBe('TX');
    expect(String(t.rows[0][c('ZipCode')])).toBe('78701');
    expect([t.rows[0][c('Affordable')], t.rows[0][c('Project_Type')]]).toEqual([1, 'A']);
    expect([t.rows[1][c('Affordable')], t.rows[1][c('Project_Type')]]).toEqual([0, null]);
    expect(r.log.some((l) => l.includes('Client layout applied'))).toBe(true);
  });

  it('without a layout the same matrix is rejected (nothing changes for existing clients)', () => {
    const r = runModule('property', [MATRIX]);
    expect(r.tables[0].rows).toHaveLength(0);
    expect(r.issues.length).toBeGreaterThan(0);
    // an empty layout is the same as none
    expect(runModule('property', [MATRIX], undefined, { layout: layoutOf([]) }).tables[0].rows).toHaveLength(0);
  });

  it('compliance program rules: a custom sheet/column decides Project_Type', () => {
    const wb = compliance('C-1', {
      'LIHTC Info': [[], ['Property Code', 'Project Name', 'Agency'], ['C-1', 'Alpha TC', null]],
      '50059': [[], ['PROPERTY CODE', 'TYPE'], ['C-1', null]],
    });
    // default rules: nothing on 50059 / Tax Credit -> affordable 1, Project_Type empty
    const dflt = runModule('property', [MATRIX, wb], undefined, { layout: layoutOf(FIELDS) }).tables[0];
    expect(dflt.rows).toHaveLength(1);
    expect(dflt.rows[0][dflt.headers.indexOf('Affordable')]).toBe(1);
    expect(dflt.rows[0][dflt.headers.indexOf('Project_Type')]).toBeNull();

    // custom rule: "LIHTC Info" with data in "Project Name" -> B ("Agency" is empty -> no D)
    const custom = layoutOf(FIELDS, [['h', 't']], [['s', 'c', 't'], ['LIHTC Info', 'Project Name', 'B'], ['LIHTC Info', 'Agency', 'D']]);
    const t = runModule('property', [MATRIX, wb], undefined, { layout: custom }).tables[0];
    expect(t.rows[0][t.headers.indexOf('Project_Type')]).toBe('B');
  });

  it('other modules find the property code through the mapped matrix headers', () => {
    // Property Control!B3 is blank: the code is looked up in the matrix by the property name in the file name
    const named = file('Alpha Court Property Compliance.xlsx', 'compliance', { 'Property Control': [[], [], [null, null]] });
    const r = runModule('property-sources', [named, MATRIX], undefined, { layout: layoutOf(FIELDS) });
    expect(r.log.join('\n')).toContain('C-1');
  });

  it('detect: suggests the matrix headers and the compliance program sheets that exist', () => {
    const sug = suggestLayoutFromFiles([MATRIX, compliance('C-1', { '50059': [[], ['PROPERTY CODE', 'TYPE'], ['C-1', 'Section 8']] })]);
    expect(sug.matrix.code).toEqual([]); // "Client Code" is not a name the tool recognises: left blank for the user
    expect(sug.compliance.map((x) => x.sheet)).toEqual(['50059']);

    const shell = file('Shell.xlsx', 'matrix', {
      S: [['Yardi ID', 'Property Name', 'Street Address', 'City', 'State', 'Zip'], [1, 'A', 'x', 'y', 'IL', 1]],
    });
    const s2 = suggestLayout([SourceBook.fromBuffer('s.xlsx', shell.buffer)], []);
    expect(s2.matrix.code).toEqual(['Yardi ID']);
    expect(s2.matrix.address).toEqual(['Street Address']);
    expect(hasMappings(s2)).toBe(true);
  });

  it('exported sheets read back to the same layout', () => {
    const layout = layoutOf(FIELDS, [['h', 't'], ['Section 8 Flag', 'A']], [['s', 'c', 't'], ['Tax Credit', 'Project Name', 'B']]);
    const sheets = Object.fromEntries(layoutToSheets(layout).map((s) => [s.name, s.aoa]));
    expect(parseLayoutMapping(SourceBook.fromAoas('x.xlsx', sheets)).layout).toEqual(layout);
  });

  it('programTypesOf: default rules and joined order', () => {
    const book = SourceBook.fromAoas('c.xlsx', {
      HOME: [[], ['Property Code', 'Units'], ['x', 5]],
      '50059': [[], ['PROPERTY CODE', 'TYPE'], ['x', 'S8']],
    });
    expect(programTypesOf(book)).toBe('A,D');
  });
});
