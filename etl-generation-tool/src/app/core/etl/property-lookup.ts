import { RunOptions } from '../models/etl.models';
import { LayoutMapping, MatrixField, findHeaderCell } from './layout-mapping';
import { SourceBook } from './source-book';
import { cstr, findHeaderColumnSmartExact, findHeaderRowSmart, vbaTrim } from './vba-helpers';

/**
 * TOOL ADDITION (not in the workbook macros). Compliance Workbooks often arrive with
 * "Property Control"!B3 (Voyager Property Code) still empty, so the macros either skip the workbook
 * (Property Sources, Results & Reasons) or write "0" (Building Info's Voyager Property ID is =B3).
 * When the Property Matrix has been uploaded on the Dashboard, the code is looked up there by
 * property name (taken from the workbook file name) or by building address, and every use is logged.
 */
export interface MatrixProperty {
  code: string;
  name: string;
  nameKey: string;
  addrKey: string;
}

export interface LookupResult {
  code: string;
  how: string;
}

const key = (s: string) => s.toLowerCase().replace(/[^a-z0-9]/g, '');

export class PropertyLookup {
  readonly properties: MatrixProperty[] = [];

  /** `layout`: the client's Layout Mapping Sheet; its headers are tried before the tool's own. */
  constructor(matrixBooks: SourceBook[], layout?: LayoutMapping | null) {
    const mapped = (f: MatrixField) => layout?.matrix[f] ?? [];
    for (const book of matrixBooks) {
      const g = book.firstSheet();
      if (!g) continue;
      // "Yardi ID" = the "Property Shell Info" layout (see property.etl.ts); tried after the standard ones, so other layouts behave as before.
      const codeHeader = [...mapped('code'), 'Property Code', 'Property_Code', 'Yardi ID'].find((h) => findHeaderColumnSmartExact(g, h) > 0);
      if (!codeHeader) continue;
      const codeCol = findHeaderColumnSmartExact(g, codeHeader);
      const colOf = (names: string[]) => names.map((n) => findHeaderColumnSmartExact(g, n)).find((c) => c > 0) ?? 0;
      const nameCol = colOf([...mapped('name'), 'Property Name/Description', 'Property Name']);
      const addrCol = colOf([...mapped('address'), 'Property Address 1', 'Street Address']);
      const headerRow = findHeaderRowSmart(g, codeHeader) || (findHeaderCell(g, codeHeader)?.row ?? 0);
      if (headerRow === 0) continue;
      const last = g.lastRowInColumn(codeCol);
      for (let r = headerRow + 1; r <= last; r++) {
        if (g.isError(r, codeCol)) continue;
        const code = vbaTrim(cstr(g.value(r, codeCol)));
        if (code === '') continue;
        const name = nameCol > 0 && !g.isError(r, nameCol) ? vbaTrim(cstr(g.value(r, nameCol))) : '';
        const addr = addrCol > 0 && !g.isError(r, addrCol) ? vbaTrim(cstr(g.value(r, addrCol))) : '';
        this.properties.push({ code, name, nameKey: key(name), addrKey: key(addr) });
      }
    }
  }

  get size(): number {
    return this.properties.length;
  }

  /** UnitType.GetPropertyNameFromMatrix: the matrix name of a property code ('' when not found). */
  nameOf(code: string): string {
    const k = code.trim().toLowerCase();
    return this.properties.find((p) => p.code.toLowerCase() === k)?.name ?? '';
  }

  /** Looks the workbook up by the property name in its file name, then by a building address. */
  resolve(fileName: string, buildingAddresses: string[]): LookupResult | null {
    let fileKey = key(fileName.replace(/\.[^.]+$/, ''));
    for (const prefix of ['propertycompliance', 'propertyandcompliance', 'compliance']) {
      if (fileKey.startsWith(prefix) && fileKey.length > prefix.length) {
        fileKey = fileKey.slice(prefix.length);
        break;
      }
    }

    const byName = this.properties.filter((p) => p.nameKey.length >= 3 && (fileKey === p.nameKey || fileKey.includes(p.nameKey)));
    if (byName.length > 0) {
      const best = Math.max(...byName.map((p) => p.nameKey.length));
      const top = byName.filter((p) => p.nameKey.length === best);
      const codes = new Set(top.map((p) => p.code));
      if (codes.size === 1) return { code: top[0].code, how: `property name "${top[0].name}"` };
    }

    const addrKeys = new Set(buildingAddresses.map(key).filter((k) => k !== ''));
    if (addrKeys.size > 0) {
      const hits = this.properties.filter((p) => p.addrKey !== '' && addrKeys.has(p.addrKey));
      const codes = new Set(hits.map((h) => h.code));
      if (codes.size === 1) return { code: hits[0].code, how: `building address "${hits[0].name || hits[0].code}"` };
    }
    return null;
  }
}

/** "Building Address" values of a Compliance Workbook's "Building Info" sheet (header on row 2). */
export function buildingAddresses(book: SourceBook): string[] {
  const g = book.sheet('Building Info');
  if (!g) return [];
  let col = 0;
  for (let c = 1; c <= g.maxCol && col === 0; c++) {
    if (!g.isError(2, c) && key(cstr(g.value(2, c))) === 'buildingaddress') col = c;
  }
  if (col === 0) return [];
  const out: string[] = [];
  const last = g.lastRowInColumn(col);
  for (let r = 3; r <= last; r++) {
    if (g.isError(r, col)) continue;
    const v = vbaTrim(cstr(g.value(r, col)));
    if (v !== '') out.push(v);
  }
  return out;
}

/**
 * Property of a report file (rent roll, deposits, AR aging ...) from its file name: a Property Matrix code among the
 * name's words (e.g. "b09 country club apartments_depositsonhand.xls"), else the property name found in it, else (no matrix)
 * a leading code of letters + digits such as "b09". Null when it cannot be told.
 */
export function propertyFromFileName(fileName: string, lookup: PropertyLookup | null): LookupResult | null {
  const base = fileName.replace(/^.*[\\/]/, '').replace(/\.[^.]+$/, '');
  const tokens = base.split(/[\s_\-.]+/).filter((t) => t !== '');
  if (lookup) {
    for (const t of tokens) {
      const hit = lookup.properties.find((p) => p.code.toLowerCase() === t.toLowerCase());
      if (hit) return { code: hit.code, how: 'property code in the file name' };
    }
    const byName = lookup.resolve(fileName, []);
    if (byName) return { code: byName.code, how: `file name (${byName.how})` };
  }
  for (const t of tokens) {
    if (/^\d{5,}$/.test(t)) return { code: t, how: 'property code in the file name' };
  }
  const first = tokens[0] ?? '';
  if (/^[A-Za-z]{1,5}\d{1,5}$/.test(first)) return { code: first, how: 'leading code in the file name' };
  return null;
}

/** Context handed to every ETL builder. */
export interface BuildContext {
  /** Settings and COA Mapping rows of the run. */
  options?: RunOptions;
  /** Property Matrix lookup, or null when it is switched off or no matrix was uploaded. */
  lookup: PropertyLookup | null;
  /**
   * Property ETL only (tool addition): the properties of the Compliance Workbooks provided, as lower-case property code ->
   * workbook name. When set, matrix properties outside it are not generated. Null = every matrix property (the macro).
   */
  scope?: Map<string, string> | null;
  /** Property ETL only: the Compliance Workbooks behind `scope` (lower-case property code -> workbook). */
  compliance?: Map<string, SourceBook> | null;
  /** The client's Layout Mapping Sheet (headers / program rules), or null when none was uploaded. */
  layout?: LayoutMapping | null;
}
