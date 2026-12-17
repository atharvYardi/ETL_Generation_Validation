import { SheetGrid } from './sheet-grid';
import { SourceBook } from './source-book';
import { cstr, vbaTrim } from './vba-helpers';

/**
 * TOOL ADDITION (not in the workbook macros) - "Client Layout Mapping Sheet".
 *
 * Every client sends a different Property Matrix and Compliance Workbook. The macros look for fixed header names; this mapping
 * (edited on the "Layout Mapping" page under Tools, saved per client profile, optionally imported / exported as an Excel
 * sheet) tells the tool which header / sheet of the client's files to use instead. It travels with each run in `RunOptions.layout`.
 */

export type MatrixField = 'code' | 'name' | 'address' | 'city' | 'state' | 'zip';

export interface MatrixFieldDef {
  field: MatrixField;
  /** Label in the mapping sheet. */
  label: string;
  /** Headers the tool already tries on its own (shown as the default in the sheet's notes). */
  builtin: string[];
}

export const MATRIX_FIELDS: MatrixFieldDef[] = [
  { field: 'code', label: 'Property Code', builtin: ['Property Code', 'Property_Code', 'Yardi ID'] },
  { field: 'name', label: 'Property Name', builtin: ['Property Name/Description', 'Property Name'] },
  { field: 'address', label: 'Property Address', builtin: ['Property Address 1', 'Street Address'] },
  { field: 'city', label: 'City', builtin: ['Property City', 'City'] },
  { field: 'state', label: 'State', builtin: ['Property State', 'State'] },
  { field: 'zip', label: 'Zip', builtin: ['Property ZIP', 'Zip'] },
];

/** A Project_Type column of the Property Matrix: any value in it marks the program (blank type = affordable only). */
export interface MatrixProgram {
  header: string;
  projectType: string;
}

/** A program sheet of the Compliance Workbook: data on it (optionally in `column`) marks the program. */
export interface ProgramRule {
  sheet: string;
  /** Header of the column to test; empty = any value to the right of the property code. */
  column: string;
  projectType: string;
}

export interface LayoutMapping {
  /** Header alternatives per Property Matrix field, tried before the tool's own. */
  matrix: Record<MatrixField, string[]>;
  matrixPrograms: MatrixProgram[];
  /** Compliance program rules; empty = DEFAULT_PROGRAM_RULES. */
  compliance: ProgramRule[];
}

/** Project_Type letters of Property.Populate_ETL_CommProp. */
export const PROJECT_TYPES = ['A', 'B', 'D', 'E'] as const;

export const DEFAULT_PROGRAM_RULES: ProgramRule[] = [
  { sheet: '50059', column: '', projectType: 'A' },
  { sheet: 'Tax Credit', column: '', projectType: 'B' },
  { sheet: 'HOME', column: '', projectType: 'D' },
  { sheet: 'Rural Dev', column: '', projectType: 'E' },
  { sheet: 'Rural Development', column: '', projectType: 'E' },
];

export const emptyLayout = (): LayoutMapping => ({
  matrix: { code: [], name: [], address: [], city: [], state: [], zip: [] },
  matrixPrograms: [],
  compliance: [],
});

export const SHEET_MATRIX = 'Matrix Columns';
export const SHEET_MATRIX_PROGRAMS = 'Matrix Programs';
export const SHEET_COMPLIANCE = 'Compliance Programs';
export const SHEET_NOTES = 'Instructions';

/** True when the layout maps anything at all (an empty one means "standard rules", so it is not sent to the run). */
export function hasMappings(layout: LayoutMapping): boolean {
  return MATRIX_FIELDS.some((f) => layout.matrix[f.field].length > 0) || layout.matrixPrograms.length > 0 || layout.compliance.length > 0;
}

/** Rules in effect: the layout's own, else the defaults. */
export function complianceRules(layout: LayoutMapping | null | undefined): ProgramRule[] {
  return layout && layout.compliance.length > 0 ? layout.compliance : DEFAULT_PROGRAM_RULES;
}

/** Sheets the Property ETL must read from every Compliance Workbook for these rules (lower case). */
export function ruleSheets(layout: LayoutMapping | null | undefined): string[] {
  return [...new Set(complianceRules(layout).map((r) => r.sheet.toLowerCase()))];
}

// ------------------------------------------------------------------ header search

const norm = (s: string) => s.replace(/[\s/\r\n]/g, '').toUpperCase();

/** Header cell (rows 1-20) whose text, or text + the cell below it, equals `name` (same rules as FindHeaderColumnSmartExact). */
export function findHeaderCell(g: SheetGrid, name: string, rowEnd = 20): { row: number; col: number } | null {
  const target = norm(name);
  if (target === '') return null;
  for (let r = 1; r <= rowEnd; r++) {
    const lastCol = g.lastColInRow(r);
    for (let c = 1; c <= lastCol; c++) {
      const [ar, ac] = g.mergeAnchor(r, c);
      const text = g.text(ar, ac);
      if (norm(text) === target || norm(text + g.text(r + 1, c)) === target) return { row: r, col: c };
    }
  }
  return null;
}

/** First of `names` that is a header of the sheet. */
export function firstHeader(g: SheetGrid, names: string[]): { name: string; row: number; col: number } | null {
  for (const n of names) {
    const hit = findHeaderCell(g, n);
    if (hit) return { name: n, ...hit };
  }
  return null;
}

// ------------------------------------------------------------------ reading the mapping sheet

/** "A | B ; C" -> ['A', 'B', 'C'] (several headers for one field). */
export const alternatives = (s: string): string[] =>
  s
    .split(/[|;\r\n]+/)
    .map((x) => vbaTrim(x.trim()))
    .filter((x) => x !== '');

function rows(book: SourceBook, sheet: string): { values: string[]; row: number }[] {
  const g = book.sheet(sheet);
  if (!g) return [];
  const out: { values: string[]; row: number }[] = [];
  const last = Math.max(g.lastRowInColumn(1), g.lastRowInColumn(2), g.lastRowInColumn(3));
  for (let r = 2; r <= last; r++) {
    const values = [1, 2, 3].map((c) => (g.isError(r, c) ? '' : cstr(g.value(r, c)).trim()));
    if (values.some((v) => v !== '')) out.push({ values, row: r });
  }
  return out;
}

/** Reads a mapping sheet. Mistakes are returned as `problems` (the rest of the sheet is still used). */
export function parseLayoutMapping(book: SourceBook): { layout: LayoutMapping; problems: string[] } {
  const layout = emptyLayout();
  const problems: string[] = [];
  const known = [SHEET_MATRIX, SHEET_MATRIX_PROGRAMS, SHEET_COMPLIANCE].filter((s) => book.sheet(s));
  if (known.length === 0) {
    problems.push(`None of the sheets "${SHEET_MATRIX}", "${SHEET_MATRIX_PROGRAMS}" or "${SHEET_COMPLIANCE}" was found, so nothing was mapped.`);
    return { layout, problems };
  }

  for (const { values, row } of rows(book, SHEET_MATRIX)) {
    const def = MATRIX_FIELDS.find((f) => norm(f.label) === norm(values[0]));
    if (!def) {
      problems.push(`${SHEET_MATRIX} row ${row}: "${values[0]}" is not a known field (${MATRIX_FIELDS.map((f) => f.label).join(', ')}).`);
      continue;
    }
    layout.matrix[def.field].push(...alternatives(values[1]));
  }

  for (const { values, row } of rows(book, SHEET_MATRIX_PROGRAMS)) {
    const type = values[1].toUpperCase();
    if (values[0] === '') continue;
    if (type !== '' && !(PROJECT_TYPES as readonly string[]).includes(type)) {
      problems.push(`${SHEET_MATRIX_PROGRAMS} row ${row}: Project_Type "${values[1]}" must be ${PROJECT_TYPES.join(', ')} or blank.`);
      continue;
    }
    layout.matrixPrograms.push({ header: values[0], projectType: type });
  }

  for (const { values, row } of rows(book, SHEET_COMPLIANCE)) {
    const type = values[2].toUpperCase();
    if (values[0] === '') {
      problems.push(`${SHEET_COMPLIANCE} row ${row}: the compliance sheet name is empty.`);
      continue;
    }
    if (!(PROJECT_TYPES as readonly string[]).includes(type)) {
      problems.push(`${SHEET_COMPLIANCE} row ${row}: Project_Type "${values[2]}" must be ${PROJECT_TYPES.join(', ')}.`);
      continue;
    }
    layout.compliance.push({ sheet: values[0], column: values[1], projectType: type });
  }
  return { layout, problems };
}

/** Short description of what a mapping sheet sets, for the run log. */
export function describeLayout(layout: LayoutMapping): string {
  const parts: string[] = [];
  for (const f of MATRIX_FIELDS) if (layout.matrix[f.field].length > 0) parts.push(`${f.label} = "${layout.matrix[f.field].join('" | "')}"`);
  if (layout.matrixPrograms.length > 0) parts.push(`${layout.matrixPrograms.length} matrix program column(s)`);
  if (layout.compliance.length > 0) parts.push(`${layout.compliance.length} compliance program rule(s)`);
  return parts.length > 0 ? parts.join('; ') : 'no mappings';
}

// ------------------------------------------------------------------ Project_Type from a Compliance Workbook

/**
 * Project_Type of a Compliance Workbook, joined like the macro ("A,B"): a rule applies when its sheet holds data
 * (header on row 2, data from row 3; any value to the right of the property code, or in the rule's column).
 */
export function programTypesOf(book: SourceBook, rules: ProgramRule[] = DEFAULT_PROGRAM_RULES): string {
  const found = new Set<string>();
  for (const rule of rules) {
    if (found.has(rule.projectType)) continue;
    const g = book.sheet(rule.sheet);
    if (!g) continue;
    let firstCol = 2;
    let lastCol = g.maxCol;
    let firstRow = 3;
    if (rule.column !== '') {
      const hit = findHeaderCell(g, rule.column, 5);
      if (!hit) continue;
      firstCol = lastCol = hit.col;
      firstRow = hit.row + 1;
    }
    scan: for (let c = firstCol; c <= lastCol; c++) {
      const last = g.lastRowInColumn(c);
      for (let r = firstRow; r <= last; r++) {
        if (!g.isError(r, c) && vbaTrim(cstr(g.value(r, c))) !== '') {
          found.add(rule.projectType);
          break scan;
        }
      }
    }
  }
  return PROJECT_TYPES.filter((t) => found.has(t)).join(',');
}

// ------------------------------------------------------------------ auto-detect + template

const SYNONYMS: Record<MatrixField, string[]> = {
  code: ['Property Code', 'Property_Code', 'Yardi ID', 'Voyager Property Code', 'Voyager Code', 'Property ID', 'Prop Code', 'Code'],
  name: ['Property Name/Description', 'Property Name', 'Name', 'Description'],
  address: ['Property Address 1', 'Street Address', 'Address 1', 'Address', 'Property Address'],
  city: ['Property City', 'City'],
  state: ['Property State', 'State'],
  zip: ['Property ZIP', 'Zip', 'Zip Code', 'ZIP Code', 'Postal Code'],
};

/** Matrix columns that mark a program, with the Project_Type the macro gives them. */
const PROGRAM_HEADERS: [string, string][] = [
  ['Project-Based Section 8 HUD/50059', 'A'],
  ['Section 202 HUD/50059', 'A'],
  ['Section 202 HUD/500592', 'A'],
  ['Low Income Housing Tax Credit', 'B'],
  ['LIHTC', 'B'],
  ['HOME', 'D'],
  ['Rural Development', 'E'],
  ['RD', 'E'],
  ['Section 236', ''],
  ['RAD PBV', ''],
  ['RAD PBRA', ''],
  ['Tenant-Based Section 8 Vouchers', ''],
  ['Rent Stabilized', ''],
  ['Bond', ''],
];

/** Pre-fills a mapping sheet from the files uploaded on the Dashboard (the user then corrects what was guessed wrong). */
export function suggestLayout(matrixBooks: SourceBook[], complianceBooks: SourceBook[]): LayoutMapping {
  const layout = emptyLayout();
  const g = matrixBooks.map((b) => b.firstSheet()).find((x): x is SheetGrid => x !== null);
  if (g) {
    for (const f of MATRIX_FIELDS) {
      const hit = firstHeader(g, SYNONYMS[f.field]);
      if (hit) layout.matrix[f.field] = [vbaTrim(g.text(hit.row, hit.col).replace(/[\r\n]+/g, ' '))];
    }
    for (const [header, type] of PROGRAM_HEADERS) {
      const hit = findHeaderCell(g, header);
      if (hit && !layout.matrixPrograms.some((p) => norm(p.header) === norm(header))) layout.matrixPrograms.push({ header, projectType: type });
    }
  }
  // Compliance: the default rules whose sheet exists in any workbook, so the sheet shows which are in play.
  for (const rule of DEFAULT_PROGRAM_RULES) {
    if (complianceBooks.some((b) => b.sheet(rule.sheet))) layout.compliance.push({ ...rule });
  }
  return layout;
}

const NOTES: string[][] = [
  ['Client Layout Mapping Sheet'],
  ['Import this file on the Layout Mapping page (Tools). It tells the tool which headers / sheets this client uses.'],
  [''],
  [`${SHEET_MATRIX}: column B = the header in the client's Property Matrix. Several headers: separate them with | . Leave blank to use the tool's own.`],
  [`${SHEET_MATRIX_PROGRAMS}: columns of the Property Matrix that mark a program. Any value in the column = affordable. Project_Type A/B/D/E, blank = affordable only.`],
  ['  If this sheet has rows they replace the Compliance Programs rules for the Property ETL.'],
  [`${SHEET_COMPLIANCE}: sheets of the Compliance Workbook that mark a program when they hold data. Column = a header on that sheet to test (blank = any data).`],
  ['  Project_Type: A = 50059 / Section 8, B = Tax Credit, D = HOME, E = Rural Development.'],
  ['  Rows left empty = the standard rules (50059 -> A, Tax Credit -> B, HOME -> D, Rural Dev -> E).'],
  [''],
  ['Property Code of a Compliance Workbook: Property Control!B3, else found in the matrix by property name or building address.'],
];

/** Sheets of the mapping sheet (row 1 = headers, data from row 2) for a layout, with instructions. */
export function layoutToSheets(layout: LayoutMapping): { name: string; aoa: string[][]; widths: number[] }[] {
  return [
    {
      name: SHEET_MATRIX,
      widths: [24, 60, 50],
      aoa: [
        ['Tool field', "Header in the client's Property Matrix (separate several with |)", 'Tool also tries'],
        ...MATRIX_FIELDS.map((f) => [f.label, layout.matrix[f.field].join(' | '), f.builtin.join(' | ')]),
      ],
    },
    {
      name: SHEET_MATRIX_PROGRAMS,
      widths: [44, 22],
      aoa: [
        ['Header in the client\'s Property Matrix', 'Project_Type (A / B / D / E, blank = affordable only)'],
        ...layout.matrixPrograms.map((p) => [p.header, p.projectType]),
      ],
    },
    {
      name: SHEET_COMPLIANCE,
      widths: [30, 36, 22],
      aoa: [
        ['Compliance sheet', 'Column on that sheet (blank = any data)', 'Project_Type (A / B / D / E)'],
        ...layout.compliance.map((r) => [r.sheet, r.column, r.projectType]),
      ],
    },
    { name: SHEET_NOTES, widths: [140], aoa: NOTES },
  ];
}
