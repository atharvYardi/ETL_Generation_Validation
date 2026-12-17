import { CellValue, EtlTable, ModuleDef } from '../models/etl.models';
import { POPULATE_ORDER, moduleById } from '../etl/module-registry';
import { getTemplate } from '../etl/etl-template';
import { utcDate } from '../etl/excel-dates';

/** An ETL type in the Populate Template drop-down: one module and the workbook ETL sheet(s) it produces. */
export interface TemplateType {
  id: string;
  label: string;
  module: ModuleDef;
  sheets: string[];
  fileName: string;
}

export const TEMPLATE_TYPES: TemplateType[] = POPULATE_ORDER.map((id) => {
  const m = moduleById(id)!;
  return { id: m.id, label: m.title, module: m, sheets: m.outputs, fileName: m.outputFiles[0] ?? m.outputs[0] };
});

export function templateTypeById(id: string | undefined): TemplateType | undefined {
  return TEMPLATE_TYPES.find((t) => t.id === id);
}

/** Blank template: title row and the Voyager headers exactly as the workbook ETL sheet. */
export function blankTable(sheet: string): EtlTable {
  const tpl = getTemplate(sheet);
  return { sheet: tpl.sheet, title: tpl.title, headers: [...tpl.headers], rows: [] };
}

/**
 * Sample template: the workbook has no sample data, so these rows are illustrative values chosen from
 * each column name and number format. They show the shape of an upload; they are not workbook data.
 */
export function sampleTable(sheet: string): EtlTable {
  const table = blankTable(sheet);
  const tpl = getTemplate(sheet);
  const rows: CellValue[][] = [1, 2].map((n) =>
    table.headers.map((h): CellValue => {
      if (!h.trim()) return null;
      const fmt = tpl.formats[h];
      const k = h.toLowerCase();
      if (fmt && fmt !== '@') return utcDate(2024, 1, n);
      if (/email/.test(k)) return `sample${n}@example.com`;
      if (/phone|fax/.test(k)) return `555010${n}000`.slice(0, 10);
      if (/zip/.test(k)) return '02110';
      if (/\bstate\b/.test(k)) return 'MA';
      if (/date/.test(k)) return utcDate(2024, 1, n);
      if (/amount|rent|charge_amt|balance|deposit/.test(k)) return 100 * n;
      if (/beds|baths|number|count|year|sqft|sq_ft|\bid\b/.test(k)) return n;
      if (/code|name|id/.test(k)) return `SAMPLE${n}`;
      return `Sample ${n}`;
    }),
  );
  table.rows.push(...rows);
  return table;
}
