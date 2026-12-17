import { describe, expect, it } from 'vitest';
import { buildCommProp } from './modules/property.etl';
import { buildCancelReasons, buildSourceNames } from './modules/sources-reasons.etl';
import { SourceBook } from './source-book';
import { SheetGrid } from './sheet-grid';
import { alphanumericOnly, assignLikeExcel, cleanTrim, findHeaderColumn, findHeaderColumnSmartExact, findHeaderRowSmart, vbaTrim } from './vba-helpers';
import { validateTable } from '../validation/table-validator';
import { validateMapping } from '../mapping/mapping-validator';
import { MAPPING_SETS } from '../mapping/mapping.models';
import { ETL_TEMPLATES } from './etl-templates.generated';

describe('VBA helpers', () => {
  it('Trim only strips ordinary spaces; CleanTrim also strips nbsp/CR/LF', () => {
    expect(vbaTrim('  a\u00A0 ')).toBe('a\u00A0');
    expect(cleanTrim(' a\u00A0b\r\n ')).toBe('ab');
  });
  it('AlphanumericOnly keeps letters and digits', () => {
    expect(alphanumericOnly('A-12 b/9_')).toBe('A12b9');
  });
  it('FindHeaderColumn is case-insensitive, exact, row-major', () => {
    const g = SheetGrid.fromAoa([['x', 'Unit Code'], ['UNIT code', 'y']]);
    expect(findHeaderColumn(g, 'unit code')).toBe(2);
    expect(findHeaderColumn(g, 'unit')).toBe(0);
  });
  it('smart exact matches two-line headers and ignores spaces and slashes', () => {
    const g = SheetGrid.fromAoa([['Property', 'Section 202 HUD'], ['Code', '/50059']]);
    expect(findHeaderColumnSmartExact(g, 'Property Code')).toBe(1);
    expect(findHeaderColumnSmartExact(g, 'Section 202 HUD/50059')).toBe(2);
  });
  it('FindHeaderRowSmart is whole-cell and does not trim', () => {
    const g = SheetGrid.fromAoa([['title'], ['Property Code ', 'x'], ['property code']]);
    expect(findHeaderRowSmart(g, 'Property Code')).toBe(3);
  });
  it('assignLikeExcel coerces numeric strings unless the column is text', () => {
    expect(assignLikeExcel('0123', false)).toBe('0123'); // a leading zero is kept (text)
    expect(assignLikeExcel('123', false)).toBe(123);
    expect(assignLikeExcel('0123', true)).toBe('0123');
    expect(assignLikeExcel('2101', false, true)).toBe('2101');
    expect(assignLikeExcel('b09', false)).toBe('b09');
    expect(assignLikeExcel('', false)).toBeNull();
  });
});

describe('ETL templates', () => {
  it('has the 14 ETL sheets with their workbook headers', () => {
    expect(ETL_TEMPLATES.length).toBe(14);
    const t = (n: string) => ETL_TEMPLATES.find((x) => x.sheet === n)!;
    expect(t('ETL_CommProp').headers.length).toBe(47);
    expect(t('ETL_CommProp').headers.slice(0, 3)).toEqual(['Property_Code', 'Country', 'Ext_Ref_Property_Id']);
    expect(t('ETL_Rescancelreasons').headers).toEqual(['Property_Code', 'Ref_Property_ID', 'Reasons', 'Contact_Results', 'Unqualified_Results', 'Cancel_Application', 'Denials', 'Cancel_Move_In']);
    expect(t('ETL_CommProp').formats['ZipCode']).toBe('@');
  });
});

describe('A. Property (Populate_ETL_CommProp)', () => {
  const header = [
    'Property Code', 'Property Name/Description', 'Property Address 1', 'Property City', 'Property State', 'Property ZIP',
    'Project-Based Section 8 HUD/50059', 'Section 236', 'Low Income Housing Tax Credit', 'HOME', 'Rural Development',
  ];
  const book = SourceBook.fromAoas('matrix.xlsx', {
    Matrix: [
      ['Property Matrix'],
      header,
      ['b001', ' Maple Court ', '1 Main St', 'Boston', 'Massachusetts', 2101, '', 'Y', '', '', ''],
      [123, 'Oak', '2 Elm', 'Austin', 'tx', '78701', 'Y', '', 'Y', '', ''],
      ['', 'blank code', 'x', 'x', 'x', 'x', '', '', '', '', ''],
      ['p3', 'Pine', '3 Ash', 'Reno', 'NV', '89501', '', '', '', '', ''],
      ['p4', 'Fir', '4 Oak', 'Salem', 'Oregon', '97301', '', '', 'Y', 'Y', 'Y'],
    ],
  });

  it('maps columns, state names, affordable flag and project type', () => {
    const res = buildCommProp([book]);
    // scope: only the listed property codes are generated; a code missing from the matrix is reported
    const scoped = buildCommProp([book], { lookup: null, scope: new Map([['zzz-none', 'Property & Compliance X.xlsx']]) });
    expect(scoped.tables[0].rows).toHaveLength(0);
    expect(scoped.issues.some((i) => i.message.includes('not found in the Property Matrix'))).toBe(true);
    const t = res.tables[0];
    const col = (h: string) => t.headers.indexOf(h);
    expect(t.rows.length).toBe(4); // blank property code skipped
    const [r1, r2, r3, r4] = t.rows;
    expect(r1[col('Property_Code')]).toBe('b001');
    expect(r1[col('Country')]).toBe('US');
    expect(r1[col('Addr1')]).toBe('Maple Court');
    expect(r1[col('State')]).toBe('MA');
    expect(r1[col('ZipCode')]).toBe('2101');
    expect(r1[col('Residential')]).toBe(1);
    expect(r1[col('Affordable')]).toBe(1);
    expect(r1[col('Project_Type')]).toBeNull();
    expect(r2[col('Property_Code')]).toBe(123); // General format: numeric string becomes a number
    expect(r2[col('State')]).toBe('TX');
    expect(r2[col('Project_Type')]).toBe('A,B');
    expect(r3[col('Affordable')]).toBe(0);
    expect(r4[col('Project_Type')]).toBe('B,D,E');
    expect(res.issues).toEqual([]);
  });

  it('skips a file whose source column is missing and reports it', () => {
    const bad = SourceBook.fromAoas('bad.xlsx', { S: [['Property Code', 'Property City', 'Section 236'], ['p1', 'x', 'Y']] });
    const res = buildCommProp([bad, book]);
    expect(res.issues[0].message).toContain("Source column 'Addr1' not found in: bad.xlsx");
    expect(res.tables[0].rows.length).toBe(4);
  });
});

function complianceBook(name: string, code: unknown, sources: unknown[][] | null, reasons: unknown[][] | null) {
  const sheets: Record<string, unknown[][]> = { 'Property Control': [['Name', 'x'], ['', ''], ['Property Code', code]] };
  if (sources) sheets['Sources'] = sources;
  if (reasons) sheets['Results & Reasons'] = reasons;
  return SourceBook.fromAoas(name, sheets);
}

describe('B. Property Sources', () => {
  it('writes one row per non-blank source, CleanTrim applied, appended across files', () => {
    const a = complianceBook('a.xlsx', ' P100 ', [['Source'], ['Web\u00A0site'], [''], ['  Referral\r\n'], ['Walk-in']], null);
    const b = complianceBook('b.xlsx', 'P200', [['Source'], ['Flyer']], null);
    const noCode = complianceBook('c.xlsx', '', [['Source'], ['Ignored']], null);
    const res = buildSourceNames([a, b, noCode]);
    const t = res.tables[0];
    expect(t.rows.map((r) => [r[0], r[2]])).toEqual([['P100', 'Website'], ['P100', 'Referral'], ['P100', 'Walk-in'], ['P200', 'Flyer']]);
    expect(t.rows[0][1]).toBeNull();
    expect(t.rows[0][3]).toBeNull();
  });

  it('validation flags missing and over-long values like Sheet8', () => {
    const long = 'x'.repeat(41);
    const res = buildSourceNames([complianceBook('a.xlsx', 'TOOLONGCODE', [['Source'], [long]], null)]);
    const msgs = validateTable(res.tables[0]).map((i) => `${i.column}@${i.row}: ${i.message}`);
    expect(msgs).toEqual([
      'Property_Code@3: Property_Code exceeds max length of 8.',
      'Source_Name@3: Source_Name exceeds max length of 40.',
    ]);
  });
});

describe('G. Results & Reasons (Cancel Reasons)', () => {
  const hdr = ['Description', 'Contact Results', 'Unqualified Results', 'Cancel Application', 'Denials', 'Cancel MI'];
  it('sets -1 flags for non-blank cells and skips blank descriptions', () => {
    const b = complianceBook('a.xlsx', 'P1', null, [['Results'], hdr, ['Found other place', 'x', '', 'x', '', ''], ['', 'x', 'x', 'x', 'x', 'x'], ['Did not qualify', '', 'Y', '', 'Y', 'Y']]);
    const res = buildCancelReasons([b]);
    const t = res.tables[0];
    expect(t.rows).toEqual([
      ['P1', null, 'Found other place', -1, null, -1, null, null],
      ['P1', null, 'Did not qualify', null, -1, null, -1, -1],
    ]);
  });
  it('skips the workbook when a required header is missing', () => {
    const b = complianceBook('a.xlsx', 'P1', null, [['Results'], ['Description', 'Contact Results'], ['x', 'y']]);
    const res = buildCancelReasons([b]);
    expect(res.tables[0].rows.length).toBe(0);
    expect(res.log.join()).toContain('required header');
  });
  it('flags reasons longer than 30 characters (no truncation in the macro)', () => {
    const reason = 'r'.repeat(31);
    const b = complianceBook('a.xlsx', 'P1', null, [['Results'], hdr, [reason, 'x', '', '', '', '']]);
    const t = buildCancelReasons([b]).tables[0];
    expect(t.rows[0][2]).toBe(reason);
    expect(validateTable(t).map((e) => e.message)).toEqual(['Reasons exceeds max length of 30.']);
  });
});

describe('Mapping engine', () => {
  const set = (id: string) => MAPPING_SETS.find((s) => s.id === id)!;
  it('workbook defaults pass validation', () => {
    for (const s of MAPPING_SETS) expect(validateMapping(s, s.defaults)).toEqual([]);
  });
  it('detects duplicate targets, unknown targets and unmapped required targets', () => {
    const s = set('resident-columns');
    const rows = [
      { source: 'Apt Nbr', target: 'Unit_Code', flags: {} },
      { source: 'Other', target: 'unit_code', flags: {} },
      { source: 'SSN', target: 'Not_A_Column', flags: {} },
    ];
    const kinds = validateMapping(s, rows).map((i) => i.kind);
    expect(kinds).toContain('duplicate');
    expect(kinds).toContain('unknown-target');
    expect(kinds).toContain('required');
  });
  it('lets one source feed several targets (Tenant Name to First_Name and Last_Name)', () => {
    const s = set('resident-columns');
    const issues = validateMapping(s, s.defaults.filter((r) => r.source === 'Tenant Name' || r.target === 'Unit_Code'));
    expect(issues.filter((i) => i.kind === 'duplicate')).toEqual([]);
  });
});
