import { EtlTable, ModuleId } from '../models/etl.models';
import { BundleEntry } from './bundle';
import { splitByProperty } from './property-groups';
import { EtlSource } from '../etl/sources/etl-source';
import { etlTableToSheet } from './xlsx-writer';

/** Parent folder of every export (inside the chosen output folder, and the root folder inside the ZIP). */
export const EXPORT_ROOT = 'ETL_Export';

export interface ExportSource {
  id: ModuleId;
  title: string;
  /** Output file names of the module (macro names, e.g. ETL_All_CommUnits), parallel to `tables`. */
  outputFiles: string[];
  tables: EtlTable[];
}

export interface ExportPlan {
  entries: BundleEntry[];
  /** ETL sheets that were not exported because they have no data rows (the macro writes nothing for those too). */
  empty: { module: string; sheet: string }[];
}

export interface PropertySummary {
  code: string;
  /** ETL file names (without extension) this property gets, in module order. */
  files: string[];
  rows: number;
}

/** What each property will get: ETL files and rows (same rules as `planExport`, without building any sheet). */
export function summarizeByProperty(sources: ExportSource[]): PropertySummary[] {
  const byProp = new Map<string, PropertySummary>();
  for (const src of sources) {
    src.tables.forEach((t, i) => {
      if (t.rows.length === 0) return;
      const file = src.outputFiles[i] ?? t.sheet;
      for (const part of splitByProperty(t)) {
        const k = part.folder.toLowerCase();
        let s = byProp.get(k);
        if (!s) byProp.set(k, (s = { code: part.code, files: [], rows: 0 }));
        s.files.push(file);
        s.rows += part.table.rows.length;
      }
    });
  }
  return [...byProp.values()].sort((a, b) => a.code.localeCompare(b.code, undefined, { numeric: true }));
}

/**
 * Lays out an export: ETL_Export/<Property Code>/<ETL file>.xlsx, one file per property per ETL sheet that has data.
 * Only ETL files are planned (no reports), and every table with rows yields a file for every property in it.
 */
export function planExport(sources: ExportSource[], root = EXPORT_ROOT, source?: EtlSource): ExportPlan {
  const entries: BundleEntry[] = [];
  const empty: ExportPlan['empty'] = [];
  const used = new Set<string>();

  for (const src of sources) {
    src.tables.forEach((t, i) => {
      if (t.rows.length === 0) {
        empty.push({ module: src.title, sheet: t.sheet });
        return;
      }
      const file = src.outputFiles[i] ?? t.sheet;
      for (const part of splitByProperty(t)) {
        let path = `${root}/${part.folder}/${file}.xlsx`;
        for (let n = 2; used.has(path.toLowerCase()); n++) path = `${root}/${part.folder}/${file} (${n}).xlsx`;
        used.add(path.toLowerCase());
        entries.push({
          path,
          property: part.code,
          module: src.title,
          // mandatory headers highlighted like the macro workbook, one empty row under the headers
          sheets: [etlTableToSheet(part.table, 'Sheet1', { source, blankRow: true })],
          rows: part.table.rows.length,
        });
      }
    });
  }
  return { entries, empty };
}
