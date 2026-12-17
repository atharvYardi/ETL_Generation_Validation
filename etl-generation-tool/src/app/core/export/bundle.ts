import * as XLSX from 'xlsx';
import { RunProgress } from '../models/etl.models';
import { SheetSpec, writeWorkbook } from './xlsx-writer';
import { ZipInput, createZip, listZip } from './zip-store';

/** One ETL file to write: `path` is "<Property folder>/<file>.xlsx" below the export root. */
export interface BundleEntry {
  path: string;
  property: string;
  /** Module title, for the summary. */
  module: string;
  sheets: SheetSpec[];
  /** Data rows the file must contain (verified after writing). */
  rows: number;
}

export interface BundleFileReport {
  path: string;
  property: string;
  module: string;
  rows: number;
  bytes: number;
  verified: boolean;
  problem?: string;
}

export interface BundleResult {
  files: { path: string; buffer: ArrayBuffer }[];
  /** Present when a ZIP was requested. */
  zip: ArrayBuffer | null;
  report: BundleFileReport[];
}

/** Re-opens a written workbook (first row only) and checks sheet name and row count against what was meant to be written. */
export function verifyWorkbook(buffer: ArrayBuffer, entry: BundleEntry): string | null {
  if (buffer.byteLength === 0) return 'the file is empty';
  try {
    const wb = XLSX.read(buffer, { type: 'array', sheetRows: 1 });
    const want = entry.sheets[0];
    const name = wb.SheetNames[0];
    if (!name) return 'the workbook has no sheet';
    const ws = wb.Sheets[name];
    const ref = (ws['!fullref'] as string | undefined) ?? (ws['!ref'] as string | undefined);
    if (!ref) return 'the sheet is empty';
    const rows = XLSX.utils.decode_range(ref).e.r + 1;
    // title row + header row + data rows
    if (rows !== want.aoa.length) return `expected ${want.aoa.length} rows (title, headers, data) but found ${rows}`;
    return null;
  } catch (e) {
    return `could not be re-opened (${e instanceof Error ? e.message : e})`;
  }
}

/**
 * Writes every entry as an .xlsx, verifies it, and returns the files, one ZIP of all of them, or both (`pack`).
 * Runs inside the worker; `onProgress` reports "Writing file i of n".
 */
export type PackMode = 'files' | 'zip' | 'both';

export function buildBundle(entries: BundleEntry[], pack: PackMode, onProgress?: (p: RunProgress) => void): BundleResult {
  const files: BundleResult['files'] = [];
  const report: BundleFileReport[] = [];
  const zipInputs: ZipInput[] = [];

  entries.forEach((e, i) => {
    onProgress?.({ done: i, total: entries.length, message: `Writing ${e.path} (${i + 1} of ${entries.length})` });
    let buffer: ArrayBuffer;
    let problem: string | null;
    try {
      buffer = writeWorkbook(e.sheets);
      problem = verifyWorkbook(buffer, e);
    } catch (err) {
      buffer = new ArrayBuffer(0);
      problem = `could not be written (${err instanceof Error ? err.message : err})`;
    }
    report.push({ path: e.path, property: e.property, module: e.module, rows: e.rows, bytes: buffer.byteLength, verified: problem === null, problem: problem ?? undefined });
    if (problem === null) {
      if (pack !== 'files') zipInputs.push({ path: e.path, data: new Uint8Array(buffer) });
      if (pack !== 'zip') files.push({ path: e.path, buffer });
    }
  });

  let zipBuffer: ArrayBuffer | null = null;
  if (pack !== 'files') {
    onProgress?.({ done: entries.length, total: entries.length, message: 'Packing ZIP' });
    const bytes = createZip(zipInputs);
    // Every verified file must be in the archive, with the size that was written.
    const listed = listZip(bytes);
    if (listed.length !== zipInputs.length) throw new Error(`ZIP check failed: ${listed.length} of ${zipInputs.length} files were packed.`);
    zipInputs.forEach((z, i) => {
      if (listed[i].path !== z.path || listed[i].size !== z.data.length) throw new Error(`ZIP check failed for ${z.path}.`);
    });
    zipBuffer = bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength) as ArrayBuffer;
  }
  return { files, zip: zipBuffer, report };
}
