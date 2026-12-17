import { colLetterToIndex, cleanTrim } from './excel-common';
import { headerRole } from './module-sheet-layouts';
import type {
  HeaderRole,
  ModuleSheetLayout,
  SheetSectionKind,
  SheetTableRegion,
} from './module-sheet-layouts';
import type { WorksheetAdapter } from './worksheet-adapter';

const GROUP_ROW = 5;
const HEADER_ROW = 6;
const DATA_START_ROW = 7;
const MAX_ROWS = 2000;

export interface GridColumn {
  kind: SheetSectionKind | 'spacer';
  header: string;
  role: HeaderRole;
  colIndex: number | null;
  /** Derived column — displayed only. */
  readOnly?: boolean;
  /** Needs extra width (long text). */
  wide?: boolean;
  /** Row 5 section title (e.g. Property, Building Address). */
  groupLabel: string;
}

export interface GridGroup {
  label: string;
  span: number;
  kind: SheetSectionKind | 'spacer';
}

export interface GridCell {
  text: string;
  fill: string | null;
}

/** One Excel-like sheet: all sections share the same rows (like the real worksheet). */
export interface SheetGrid {
  groups: GridGroup[];
  columns: GridColumn[];
  rows: GridCell[][];
  /** 1-based worksheet row for each data row (for edits + export). */
  dataRowNumbers: number[];
  matched: number;
  mismatched: number;
  hasMatchColumn: boolean;
}

/** On-screen editable columns (export still uses full Excel layout). */
export interface FormFieldColumn {
  colIndex: number;
  label: string;
  editable: boolean;
}

export interface SheetTableView {
  title: string;
  headers: string[];
  rows: string[][];
}

function fmt(value: unknown): string {
  if (value === true) {
    return 'TRUE';
  }
  if (value === false) {
    return 'FALSE';
  }
  if (value === null || value === undefined) {
    return '';
  }
  if (typeof value === 'object') {
    return '';
  }
  return cleanTrim(String(value));
}

export function buildSheetGrid(ws: WorksheetAdapter, layout: ModuleSheetLayout): SheetGrid {
  const columns: GridColumn[] = [];
  const colIndexes: (number | null)[] = [];
  const groups: GridGroup[] = [];

  layout.sections.forEach((section, sIdx) => {
    const start = colLetterToIndex(section.startCol);
    const end = colLetterToIndex(section.endCol);
    if (sIdx > 0) {
      const prevEnd = colLetterToIndex(layout.sections[sIdx - 1].endCol);
      const gapEnd = section.compactGap ? Math.min(start, prevEnd + 2) : start;
      for (let c = prevEnd + 1; c < gapEnd; c++) {
        columns.push({ kind: 'spacer', header: '', role: 'plain', colIndex: null, groupLabel: '' });
        colIndexes.push(null);
        groups.push({ label: '', span: 1, kind: 'spacer' });
      }
    }

    let carry = '';
    for (let c = start; c <= end; c++) {
      const g = fmt(ws.get(GROUP_ROW, c));
      if (g) {
        carry = g;
      }
      const label = carry || section.title;
      const last = groups[groups.length - 1];
      if (last && last.kind === section.kind && last.label === label) {
        last.span += 1;
      } else {
        groups.push({ label, span: 1, kind: section.kind });
      }
      const header = fmt(ws.get(HEADER_ROW, c));
      columns.push({
        kind: section.kind,
        header,
        role: headerRole(section, c, colLetterToIndex, header),
        colIndex: c,
        groupLabel: label,
        ...(section.readOnly ? { readOnly: true } : {}),
        ...(section.wideCols?.some((l) => colLetterToIndex(l) === c) ? { wide: true } : {}),
      });
      colIndexes.push(c);
    }
  });

  let lastRow = 0;
  for (const idx of colIndexes) {
    if (idx) {
      lastRow = Math.max(lastRow, ws.lastUsedRowInCol(idx));
    }
  }
  lastRow = Math.min(lastRow, DATA_START_ROW + MAX_ROWS);

  const rows: GridCell[][] = [];
  const dataRowNumbers: number[] = [];
  for (let r = DATA_START_ROW; r <= lastRow; r++) {
    const cells: GridCell[] = colIndexes.map((idx) =>
      idx ? { text: fmt(ws.get(r, idx)), fill: ws.getInterior(r, idx) } : { text: '', fill: null },
    );
    if (cells.every((c) => c.text === '')) {
      continue;
    }
    rows.push(cells);
    dataRowNumbers.push(r);
  }

  let matched = 0;
  let mismatched = 0;
  const matchIdx = layout.totalMatchCol ? colLetterToIndex(layout.totalMatchCol) : 0;
  if (matchIdx) {
    for (let r = DATA_START_ROW; r <= lastRow; r++) {
      const v = fmt(ws.get(r, matchIdx)).toUpperCase();
      if (v === 'YES' || v === 'TRUE') {
        matched++;
      } else if (v === 'NO' || v === 'FALSE') {
        mismatched++;
      }
    }
  }

  return { groups, columns, rows, dataRowNumbers, matched, mismatched, hasMatchColumn: matchIdx > 0 };
}

/** Columns shown in the web form (Source + id fields; Match/Voyager stay on export sheet). */
export function buildFormFieldColumns(grid: SheetGrid): FormFieldColumn[] {
  const fields: FormFieldColumn[] = [];
  const seen = new Set<string>();

  for (const col of grid.columns) {
    if (col.kind === 'spacer' || col.colIndex == null) {
      continue;
    }
    const header = col.header.trim();
    const headerLower = header.toLowerCase();
    if (headerLower === 'match' || headerLower === 'voyager') {
      continue;
    }
    if (col.role === 'check' && headerLower === 'match') {
      continue;
    }

    let label: string;
    let editable = true;

    if (headerLower === 'source') {
      label = col.groupLabel || header;
    } else if (col.kind === 'source' || col.kind === 'voyager') {
      label = header || col.groupLabel;
    } else if (col.role === 'id') {
      label = header || col.groupLabel;
    } else if (header) {
      label = header;
    } else {
      continue;
    }

    label = label.trim();
    if (!label) {
      continue;
    }

    const key = `${col.colIndex}:${label}`;
    if (seen.has(key)) {
      continue;
    }
    seen.add(key);

    fields.push({ colIndex: col.colIndex, label, editable });
  }

  return fields;
}

export function extractTableRegion(ws: WorksheetAdapter, region: SheetTableRegion, maxRows = 500): SheetTableView {
  const s = colLetterToIndex(region.startCol);
  const e = colLetterToIndex(region.endCol);
  const cols: number[] = [];
  for (let c = s; c <= e; c++) {
    cols.push(c);
  }
  const headers = cols.map((c) => fmt(ws.get(region.headerRow, c)));
  const rows: string[][] = [];
  let last = 0;
  for (const c of cols) {
    last = Math.max(last, ws.lastUsedRowInCol(c));
  }
  for (let r = region.dataStartRow; r <= last && rows.length < maxRows; r++) {
    const cells = cols.map((c) => fmt(ws.get(r, c)));
    if (cells.every((x) => x === '')) {
      continue;
    }
    rows.push(cells);
  }
  return { title: region.title, headers, rows };
}

export function extractSummary(
  ws: WorksheetAdapter,
  spec: { labelCol: string; startRow: number; count: number },
): { label: string; value: string }[] {
  const items: { label: string; value: string }[] = [];
  const valueCols = ['C', 'B', 'D', 'E'];
  for (let i = 0; i < spec.count; i++) {
    const row = spec.startRow + i;
    let value = '';
    for (const col of valueCols) {
      value = fmt(ws.getCol(row, col));
      if (value) {
        break;
      }
    }
    items.push({ label: fmt(ws.getCol(row, spec.labelCol)).replace(/:$/, ''), value });
  }
  return items.filter((x) => x.label);
}