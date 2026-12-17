import { CellValue, ErrorEntry, EtlTable } from '../models/etl.models';
import { cstr, textEquals, cleanTrim, vbaTrim } from '../etl/vba-helpers';
import { utcDate } from '../etl/excel-dates';
import { SHEET_RULES } from './validation-rules';

function isNumeric(v: string): boolean {
  const s = vbaTrim(v);
  return s !== '' && /^[+-]?(\d+(\.\d*)?|\.\d+)([eE][+-]?\d+)?$/.test(s.replace(/,/g, ''));
}

function colIndex(table: EtlTable, column: string): number {
  return table.headers.findIndex((h) => textEquals(cleanTrim(h), column));
}

/**
 * Re-creates the validation the workbook runs when the macro writes ETL cells (Worksheet_Change handlers).
 * Returns Error_Tracking rows: Sheet, Column, Row (worksheet row, data starts at 3), message.
 */
/**
 * Sheet5.Validate_Aff_Building (run after the Building ETL is populated). Note: like the macro, it WRITES 01/01/1900
 * into a blank Placed_In_Service_Date. Rows are validated from 3 to the last row with a Building_Code.
 */
function validateBuilding(table: EtlTable): ErrorEntry[] {
  const out: ErrorEntry[] = [];
  const idx = (h: string) => colIndex(table, h);
  const bi = idx('Building_Code');
  const ka = idx('BIN_Acquisition');
  const kr = idx('BIN_Rehab');
  const pi = idx('Placed_In_Service_Date');
  const sheet = table.sheet;
  let last = 0;
  table.rows.forEach((r, i) => {
    if (bi >= 0 && r[bi] !== null && cstr(r[bi] as never) !== '') last = i + 3;
  });
  for (let row = 3; row <= last; row++) {
    const r = table.rows[row - 3];
    const valB = vbaTrim(cstr(r[bi] as never));
    if (valB === '') out.push({ sheet, column: 'Building_Code', row, message: 'Building_Code cannot be blank' });
    else if (valB.length > 10) out.push({ sheet, column: 'Building_Code', row, message: 'Building_Code cannot exceed 10 characters' });

    const binA = ka >= 0 ? vbaTrim(cstr(r[ka] as never)) : '';
    const binR = kr >= 0 ? vbaTrim(cstr(r[kr] as never)) : '';
    if (binA === '' && binR === '') {
      out.push({ sheet, column: 'BIN_Acquisition / BIN_Rehab', row, message: 'Both BIN_Acquisition and BIN_Rehab are blank' });
    }

    if (pi >= 0 && vbaTrim(cstr(r[pi] as never)) === '') {
      r[pi] = utcDate(1900, 1, 1);
      out.push({ sheet, column: 'Placed_In_Service_Date', row, message: 'Placed_In_Service_Date was blank. Defaulted to 01/01/1900.' });
    }
  }
  return out;
}

/**
 * Sheet15.ValidateETLTenantSheet / the full-validation branch of Worksheet_Change on ETL_ResTenants: only rows with a Property_Code;
 * Tenant_Code and Ext_Ref_Tenant_Id may not both be blank; the other required cells may not be blank; Move_Out_Date is required
 * unless Status is 0 (a blank Status counts as 0, like the macro's `statusValue <> 0`).
 */
function validateResTenants(table: EtlTable): ErrorEntry[] {
  const out: ErrorEntry[] = [];
  const sheet = table.sheet;
  const ix = (h: string) => colIndex(table, h);
  const blank = (v: CellValue) => vbaTrim(cstr(v as never)) === '';
  const pc = ix('Property_Code');
  const tc = ix('Tenant_Code');
  const ext = ix('Ext_Ref_Tenant_Id');
  const status = ix('Status');
  const required = ['Unit_Code', 'Status', 'First_Name', 'Last_Name', 'Address1', 'City', 'State', 'Zipcode', 'Lease_From_Date', 'Lease_To_Date'].map((h) => [h, ix(h)] as const);
  const moveOut = ix('Move_Out_Date');
  table.rows.forEach((r, i) => {
    const row = i + 3;
    if (pc < 0 || blank(r[pc])) return;
    if ((tc < 0 || blank(r[tc])) && (ext < 0 || blank(r[ext]))) {
      out.push({ sheet, column: 'Tenant_Code', row, message: 'Tenant_Code cannot be blank when Ext_Ref_Tenant_Id is also blank' });
      out.push({ sheet, column: 'Ext_Ref_Tenant_Id', row, message: 'Ext_Ref_Tenant_Id cannot be blank when Tenant_Code is also blank' });
    }
    for (const [h, c] of required) {
      if (c >= 0 && blank(r[c])) out.push({ sheet, column: h, row, message: `${h} cannot be blank` });
    }
    const sv = status >= 0 ? r[status] : null;
    const statusIsZero = sv === null || sv === '' || (typeof sv === 'number' && sv === 0);
    if (!statusIsZero && moveOut >= 0 && blank(r[moveOut])) out.push({ sheet, column: 'Move_Out_Date', row, message: 'Move_Out_Date cannot be blank' });
  });
  return out;
}

export function validateTable(table: EtlTable): ErrorEntry[] {
  if (textEquals(table.sheet, 'ETL_Aff_Building')) return validateBuilding(table);
  if (textEquals(table.sheet, 'ETL_ResTenants')) return validateResTenants(table);
  const rules = SHEET_RULES.find((r) => textEquals(r.sheet, table.sheet));
  if (!rules) return [];
  const out: ErrorEntry[] = [];
  const log = (column: string, row: number, message: string) => out.push({ sheet: table.sheet, column, row, message });
  const str = (v: CellValue) => cstr(v as never);

  if (rules.uniqueColumn) {
    const ci = colIndex(table, rules.uniqueColumn);
    if (ci >= 0) {
      const counts = new Map<string, number>();
      for (const row of table.rows) {
        const k = vbaTrim(str(row[ci]));
        if (k !== '') counts.set(k, (counts.get(k) ?? 0) + 1);
      }
      table.rows.forEach((row, i) => {
        const k = vbaTrim(str(row[ci]));
        if (k !== '' && (counts.get(k) ?? 0) > 1) log(rules.uniqueColumn!, i + 3, `Duplicate ${rules.uniqueColumn}: ${k}`);
      });
    }
  }

  for (const f of rules.fields) {
    const ci = colIndex(table, f.column);
    if (ci < 0) continue;
    table.rows.forEach((row, i) => {
      const sheetRow = i + 3;
      const raw = str(row[ci]);
      const blank = vbaTrim(raw) === '';
      if (f.integer) {
        // Sheet10 CheckIntegerField: blank -> missing; non-numeric or fractional -> "must be an integer."
        if (blank) log(f.column, sheetRow, `${f.column} is missing.`);
        else if (!isNumeric(raw) || Number(raw.replace(/,/g, '')) !== Math.floor(Number(raw.replace(/,/g, '')))) {
          log(f.column, sheetRow, `${f.column} must be an integer.`);
        }
      } else if (f.required && blank) {
        log(f.column, sheetRow, `${f.column} is missing.`);
      } else if (f.maxLength && !blank && raw.length > f.maxLength) {
        log(f.column, sheetRow, `${f.column} exceeds max length of ${f.maxLength}.`);
      }
    });
  }
  // Excel logs while cells are written row by row, so keep row-major order (stable sort keeps field order within a row).
  return out.sort((a, b) => a.row - b.row);
}
