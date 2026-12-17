import { CellValue, ErrorEntry, EtlTable } from '../models/etl.models';
import { utcDate } from '../etl/excel-dates';
import { textEquals } from '../etl/vba-helpers';
import { UNASSIGNED } from '../export/property-groups';
import { validateTable } from './table-validator';

export interface CellEdit {
  /** Index into the table's `rows` (worksheet row - 3). */
  row: number;
  /** Column index. */
  col: number;
  value: CellValue;
  /** The edit was typed into the empty row at the end of the grid: a new row is appended (`row` is ignored). */
  isNew?: boolean;
  /** Property code of the grid the new row was typed in; the new row gets it as its Property_Code (or owner) so it stays in that view. */
  property?: string;
}

function sameCell(a: CellValue | undefined, b: CellValue): boolean {
  if (a instanceof Date && b instanceof Date) return a.getTime() === b.getTime();
  return (a ?? null) === (b ?? null);
}

/**
 * Turns the text typed into a grid cell into a cell value. The column keeps its type: numbers stay numbers, dates stay
 * dates (m/d/yyyy or yyyy-mm-dd), everything else stays text (so codes such as "007" are never converted).
 * `like` is the original value, or the first filled value of the column when the cell was blank.
 */
export function parseCellText(text: string, like: CellValue | undefined): CellValue {
  if (text.trim() === '') return null;
  if (typeof like === 'number') {
    const n = Number(text.trim().replace(/,/g, ''));
    return Number.isFinite(n) ? n : text;
  }
  if (like instanceof Date) {
    const m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})$/.exec(text.trim()) ?? /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(text.trim());
    if (m) {
      const iso = m[1].length === 4;
      const [y, mo, d] = iso ? [+m[1], +m[2], +m[3]] : [+m[3], +m[1], +m[2]];
      if (mo >= 1 && mo <= 12 && d >= 1 && d <= 31) return utcDate(y, mo, d);
    }
  }
  return text;
}

/**
 * Applies one cell edit without touching the original arrays (only the edited row is copied) and re-runs the
 * sheet's validation, so Error Tracking and the highlighted cells follow the edit.
 */
export function applyCellEdit(tables: EtlTable[], issues: ErrorEntry[], tableIndex: number, edit: CellEdit): { tables: EtlTable[]; issues: ErrorEntry[] } {
  const t = tables[tableIndex];
  if (!t) return { tables, issues };

  let table: EtlTable;
  if (edit.isNew) {
    // a value typed into the empty row at the end: append a new row (all other cells empty)
    if (edit.value === null || edit.value === undefined || edit.col < 0 || edit.col >= t.headers.length) return { tables, issues };
    const row = new Array<CellValue>(t.headers.length).fill(null);
    row[edit.col] = edit.value;
    const owner = edit.property && edit.property !== UNASSIGNED ? edit.property : '';
    const codeCol = t.headers.findIndex((h) => textEquals(h, 'Property_Code'));
    if (owner && codeCol >= 0 && codeCol !== edit.col) row[codeCol] = owner;
    table = { ...t, rows: [...t.rows, row] };
    if (t.owners) {
      const owners = t.owners.slice();
      while (owners.length < t.rows.length) owners.push('');
      table.owners = [...owners, owner];
    }
  } else {
    if (!t.rows[edit.row] || sameCell(t.rows[edit.row][edit.col], edit.value)) return { tables, issues };
    const rows = t.rows.slice();
    const row = rows[edit.row].slice();
    row[edit.col] = edit.value;
    rows[edit.row] = row;
    table = { ...t, rows };
  }

  const mine = (e: ErrorEntry) => textEquals(e.sheet, t.sheet);
  // Building validation writes 01/01/1900 into a blank Placed_In_Service_Date and reports it; keep that note while the default stays.
  const pi = t.headers.findIndex((h) => textEquals(h, 'Placed_In_Service_Date'));
  const keep = issues.filter((e) => {
    if (!mine(e) || !e.message.startsWith('Placed_In_Service_Date was blank') || pi < 0) return false;
    const v = table.rows[e.row - 3]?.[pi];
    return v instanceof Date && v.getUTCFullYear() === 1900;
  });

  const fresh = validateTable({ ...table, rows: table.rows.map((r) => r.slice()) });
  const nextIssues = [...issues.filter((e) => !mine(e)), ...fresh.filter((e) => !keep.some((k) => k.row === e.row && k.column === e.column)), ...keep];
  return { tables: tables.map((x, i) => (i === tableIndex ? table : x)), issues: nextIssues };
}
