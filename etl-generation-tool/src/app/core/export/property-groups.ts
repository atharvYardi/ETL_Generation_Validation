import { EtlTable } from '../models/etl.models';
import { cstr, vbaTrim } from '../etl/vba-helpers';

/** Rows whose property could not be determined are filed here. */
export const UNASSIGNED = '_Unassigned';

/** Folder-safe name of a property code (Windows-invalid characters replaced, trailing dots/spaces removed). */
export function folderNameOf(code: string): string {
  const cleaned = code.replace(/[\\/:*?"<>|\u0000-\u001f]/g, '_').replace(/[. ]+$/g, '').trim();
  return cleaned === '' ? UNASSIGNED : cleaned;
}

/** Property code of one row: the Property_Code column when the sheet has one, else the owner remembered by the builder. */
export function propertyOfRow(t: EtlTable, rowIndex: number, codeCol = t.headers.findIndex((h) => h.toLowerCase() === 'property_code')): string {
  let code = '';
  if (codeCol >= 0) code = vbaTrim(cstr(t.rows[rowIndex]?.[codeCol]));
  else if (t.owners) code = vbaTrim(t.owners[rowIndex] ?? '');
  return code === '' ? UNASSIGNED : code;
}

/** Keeps the owners of a table in step when rows are filtered. */
export function filterTableRows(t: EtlTable, keep: (rowIndex: number) => boolean): EtlTable {
  const rows: EtlTable['rows'] = [];
  const owners: string[] = [];
  t.rows.forEach((r, i) => {
    if (!keep(i)) return;
    rows.push(r);
    if (t.owners) owners.push(t.owners[i] ?? '');
  });
  return t.owners ? { ...t, rows, owners } : { ...t, rows };
}

export interface PropertyPart {
  /** Property code as first seen (folders compare codes case-insensitively, like Windows). */
  code: string;
  folder: string;
  table: EtlTable;
}

/** Splits one ETL table into one table per property, in order of first appearance. */
export function splitByProperty(t: EtlTable): PropertyPart[] {
  const codeCol = t.headers.findIndex((h) => h.toLowerCase() === 'property_code');
  const parts = new Map<string, { code: string; rows: EtlTable['rows']; owners: string[] }>();
  for (let i = 0; i < t.rows.length; i++) {
    const code = propertyOfRow(t, i, codeCol);
    const k = code.toLowerCase();
    let p = parts.get(k);
    if (!p) parts.set(k, (p = { code, rows: [], owners: [] }));
    p.rows.push(t.rows[i]);
    p.owners.push(code);
  }
  return [...parts.values()].map((p) => ({
    code: p.code,
    folder: folderNameOf(p.code),
    table: { sheet: t.sheet, title: t.title, headers: t.headers, rows: p.rows },
  }));
}

/** Property codes of a table with their row counts, sorted naturally. */
export function propertyCounts(t: EtlTable): { code: string; rows: number }[] {
  return splitByProperty(t)
    .map((p) => ({ code: p.code, rows: p.table.rows.length }))
    .sort((a, b) => a.code.localeCompare(b.code, undefined, { numeric: true }));
}
