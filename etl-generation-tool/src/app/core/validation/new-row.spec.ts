import { describe, expect, it } from 'vitest';
import { EtlSheetBuilder } from '../etl/etl-template';
import { EtlTable } from '../models/etl.models';
import { propertyOfRow } from '../export/property-groups';
import { applyCellEdit } from './edit-cell';

const tenants = (): EtlTable => {
  const out = new EtlSheetBuilder('ETL_ResTenants');
  out.startRow('b09');
  out.setString('Property_Code', 'b09');
  out.setString('First_Name', 'Ann');
  return out.build();
};

describe('typing in the empty last row of the grid', () => {
  it('appends a new row that belongs to the open property and leaves the other rows alone', () => {
    const t = tenants();
    const col = t.headers.indexOf('Last_Name');
    const pc = t.headers.indexOf('Property_Code');
    const next = applyCellEdit([t], [], 0, { row: -1, col, value: 'Smith', isNew: true, property: 'b09' });
    const nt = next.tables[0];
    expect(nt.rows).toHaveLength(2);
    expect(nt.rows[0]).toBe(t.rows[0]); // untouched
    expect(nt.rows[1][col]).toBe('Smith');
    expect(nt.rows[1][pc]).toBe('b09');
    expect(propertyOfRow(nt, 1)).toBe('b09');
    expect(nt.rows[1].length).toBe(t.headers.length);
    expect(t.rows).toHaveLength(1); // original table not mutated
  });

  it('a second typed row is appended after the first (a new empty row is always available)', () => {
    let tables = [tenants()];
    const col = tables[0].headers.indexOf('First_Name');
    tables = applyCellEdit(tables, [], 0, { row: -1, col, value: 'Bob', isNew: true, property: 'b09' }).tables;
    tables = applyCellEdit(tables, [], 0, { row: -1, col, value: 'Cy', isNew: true, property: 'b09' }).tables;
    expect(tables[0].rows.map((r) => r[col])).toEqual(['Ann', 'Bob', 'Cy']);
  });

  it('adds nothing when nothing was typed, and keeps the typed Property_Code when that is the cell edited', () => {
    const t = tenants();
    const pc = t.headers.indexOf('Property_Code');
    expect(applyCellEdit([t], [], 0, { row: -1, col: 3, value: null, isNew: true }).tables[0]).toBe(t);
    const nt = applyCellEdit([t], [], 0, { row: -1, col: pc, value: 'b51', isNew: true, property: 'b09' }).tables[0];
    expect(nt.rows[1][pc]).toBe('b51');
  });

  it('keeps editing an existing row exactly as before', () => {
    const t = tenants();
    const fn = t.headers.indexOf('First_Name');
    const nt = applyCellEdit([t], [], 0, { row: 0, col: fn, value: 'Anna' }).tables[0];
    expect(nt.rows).toHaveLength(1);
    expect(nt.rows[0][fn]).toBe('Anna');
  });
});
