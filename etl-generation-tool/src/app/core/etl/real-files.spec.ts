import { describe, expect, it } from 'vitest';
import { existsSync, readFileSync, readdirSync } from 'node:fs';
import { InputFile } from '../models/etl.models';
import { runModule } from './etl-engine';

/** Runs the ported modules over the Boston Post sample folders when they exist on this machine (skipped otherwise). */
const BASE = 'C:/OneDrive/OneDrive - Yardi Systems, Inc/Implementation/Lockwood/Validation/Boston Post';
const present = existsSync(`${BASE}/Matrix`) && existsSync(`${BASE}/Compliance`);

function load(dir: string, role: string): InputFile[] {
  return readdirSync(`${BASE}/${dir}`)
    .filter((n) => /\.xls/i.test(n) && !n.startsWith('~$'))
    .map((n) => {
      const b = readFileSync(`${BASE}/${dir}/${n}`);
      return { name: n, buffer: b.buffer.slice(b.byteOffset, b.byteOffset + b.byteLength) as ArrayBuffer, role, key: `${n}|${b.length}` };
    });
}

describe.skipIf(!present)('Boston Post sample files', () => {
  const matrix = load('Matrix', 'matrix');
  const compliance = load('Compliance', 'compliance');

  it('Property: CONAM matrix layout produces CommProp rows', () => {
    const r = runModule('property', matrix);
    const t = r.tables[0];
    expect(r.issues.filter((i) => i.row === 0)).toHaveLength(0);
    expect(t.rows.length).toBeGreaterThan(100);
    const c = (h: string) => t.headers.indexOf(h);
    const row = t.rows.find((x) => x[c('Property_Code')] === 'b09')!;
    expect(row[c('Addr1')]).toBe('Country Club Apartments');
    expect(row[c('State')]).toBe('CA');
    expect(row[c('Affordable')]).toBe(1);
  });

  it('Property: with Compliance Workbooks provided, only their properties are generated', () => {
    const t = runModule('property', [...matrix, ...compliance]).tables[0];
    const codes = t.rows.map((x) => x[t.headers.indexOf('Property_Code')]);
    expect(codes.sort()).toEqual(['b09', 'b51']);
  });

  it('Building: Property_Code comes from the Property Matrix when Property Control!B3 is blank', () => {
    const r = runModule('building', [...compliance, ...matrix]);
    const t = r.tables[0];
    const c = (h: string) => t.headers.indexOf(h);
    expect(t.rows.length).toBe(4);
    expect(new Set(t.rows.map((x) => x[c('Property_Code')]))).toEqual(new Set(['b09', 'b51']));
  });

  it('Building without the matrix keeps the macro value (0) and says why', () => {
    const r = runModule('building', compliance);
    expect(r.tables[0].rows[0][r.tables[0].headers.indexOf('Property_Code')]).toBe(0);
    expect(r.issues.some((i) => i.message.includes('Property Control!B3'))).toBe(true);
  });

  it('Property Sources and Results & Reasons use the looked-up code', () => {
    const s = runModule('property-sources', [...compliance, ...matrix]).tables[0];
    const rr = runModule('results-reasons', [...compliance, ...matrix]).tables[0];
    expect(s.rows.length).toBeGreaterThan(0);
    expect(rr.rows.length).toBeGreaterThan(0);
    expect(new Set(s.rows.map((x) => x[s.headers.indexOf('Property_Code')]))).toEqual(new Set(['b09', 'b51']));
  });

  it('Unit Type: one row per Voyager Unit Type with the matrix property code', () => {
    const r = runModule('unit-type', [...compliance, ...matrix]);
    const t = r.tables[0];
    const c = (h: string) => t.headers.indexOf(h);
    console.log('UnitTypes', t.rows.length, JSON.stringify(t.rows.slice(0, 3)), r.issues.slice(0, 5), r.log);
    expect(t.rows.length).toBeGreaterThan(0);
    expect(new Set(t.rows.map((x) => x[c('Property_Code')]))).toEqual(new Set(['b09', 'b51']));
    expect(t.rows.every((x) => x[c('Description')])).toBe(true);
  });

  it('Unit Type Charges: every charge for every unit type, sorted by UnitType_Code', () => {
    const r = runModule('unit-type-charges', compliance);
    const t = r.tables[0];
    const c = (h: string) => t.headers.indexOf(h);
    console.log('UnitTypeCharges', t.rows.length, JSON.stringify(t.rows.slice(0, 2)), r.log);
    expect(t.rows.length).toBeGreaterThan(0);
    const types = t.rows.map((x) => String(x[c('UnitType_Code')]));
    expect([...types].sort((a, b) => a.localeCompare(b, undefined, { sensitivity: 'base', ignorePunctuation: true }))).toEqual(types);
    expect(new Set(t.rows.map((x) => x[c('ChargeType')]))).toEqual(new Set([-2, -1, 0]));
  });

  it('Unit (CommUnits): one row per unit with building city/state/zip and the matrix property code', () => {
    const r = runModule('unit', [...compliance, ...matrix]);
    const t = r.tables[0];
    const c = (h: string) => t.headers.indexOf(h);
    console.log('CommUnits', t.rows.length, JSON.stringify(t.rows.slice(0, 2)), r.issues.slice(0, 5));
    expect(t.rows.length).toBeGreaterThan(50);
    expect(new Set(t.rows.map((x) => x[c('Property_Code')]))).toEqual(new Set(['b09', 'b51']));
    expect(t.rows[0][c('Rental_Type')]).toBe('Residential');
    expect(t.rows[0][c('City')]).toBe('Oceanside');
    expect(t.rows[0][c('State')]).toBe('CA');
  });

  it('Property Sources without the matrix is skipped with a reason (as the macro skips it)', () => {
    const r = runModule('property-sources', compliance);
    expect(r.tables[0].rows).toHaveLength(0);
    expect(r.issues.length).toBe(2);
  });
});
