import type { Workbook } from 'exceljs';
import { cleanTrim } from '../../utils/excel-common';
import {
  addArrangedValidationSheet,
  addPlainSheet,
  addValidationSheet,
  copySheetAsUploaded,
  createExportWorkbook,
  loadOriginal,
  usesArrangedResultGrid,
  type OriginalCache,
} from '../../utils/excel-export';
import { REALPAGE_MODULE_SHEET_LAYOUTS } from '../../utils/module-sheet-layouts';
import { moduleSheetHasData } from '../../utils/sheet-data.utils';
import { readFilterMergedPath, readFilterPath, pathExists } from '../../utils/filter-path.helpers';
import { WorksheetAdapter } from '../../utils/worksheet-adapter';
import { WorkbookRuntime } from '../workbook-runtime';

export type FilterExportSelectedFlags = {
  unit?: boolean;
  resident?: boolean;
  roommate?: boolean;
  leaseCharges?: boolean;
  secDep?: boolean;
  chargePrepay?: boolean;
};

/** Mirrors Main_Filter.bas ExportSelected (AA5, AA8, AA11). */
export type MainExportSelectedFlags = {
  property?: boolean;
  building?: boolean;
  unitType?: boolean;
};

export type ExportSelectedSheetsResult =
  | { ok: true; blob: Blob }
  | { ok: false; message: string };

function sanitizeSheetName(nm: string): string {
  let s = cleanTrim(nm);
  for (const bad of [':', '\\', '/', '?', '*', '[', ']']) {
    s = s.replaceAll(bad, '_');
  }
  return s.slice(0, 31);
}

function sheetExists(names: string[], sheetName: string): boolean {
  return names.some((n) => n.toLowerCase() === sheetName.toLowerCase());
}

function uniqueSheetName(existing: string[], baseName: string): string {
  let candidate = sanitizeSheetName(baseName);
  if (!sheetExists(existing, candidate)) {
    return candidate;
  }
  for (let n = 2; n < 1000; n++) {
    candidate = sanitizeSheetName(`${baseName}_${n}`);
    if (!sheetExists(existing, candidate)) {
      return candidate;
    }
  }
  return sanitizeSheetName(`Sheet_${Date.now()}`);
}

/**
 * Export under construction. Sheets are queued in order while the (synchronous) flow decides what to
 * attach, then written one after another because reading uploaded files with ExcelJS is async.
 */
export type ExportCtx = {
  wb: Workbook;
  cache: OriginalCache;
  ops: Array<() => Promise<void>>;
};

export function createExportCtx(sharedCache?: OriginalCache): ExportCtx {
  return { wb: createExportWorkbook(), cache: sharedCache ?? new Map(), ops: [] };
}

function existingNames(ctx: ExportCtx): string[] {
  return ctx.wb.worksheets.map((s) => s.name);
}

/** Validation sheets get the Excel look; plain sheets are written from the loaded matrix. */
function appendSheet(ctx: ExportCtx, ws: WorksheetAdapter, name: string): void {
  ctx.ops.push(async () => {
    const sheetName = uniqueSheetName(existingNames(ctx), name);
    const layout = REALPAGE_MODULE_SHEET_LAYOUTS.find((l) => l.sheetName === name);
    if (layout) {
      addValidationSheet(ctx.wb, sheetName, ws, layout);
    } else {
      addPlainSheet(ctx.wb, sheetName, ws);
    }
  });
}

function copyExternalSheetAsIs(
  runtime: WorkbookRuntime,
  wb: ExportCtx,
  filePath: string,
  sourceSheetName: string,
  destSheetBaseName: string,
): void {
  const p = cleanTrim(filePath);
  if (p === '') {
    return;
  }
  if (!pathExists(runtime, p) || !runtime.fs) {
    // The sheet is left out of the workbook — say so instead of failing silently.
    console.warn(`[Export] source sheet "${destSheetBaseName}" not added: file not available (${p}).`);
    return;
  }
  const ext = runtime.fs.openWorkbook(p);
  let wsSrc = sourceSheetName ? ext.getSheet(sourceSheetName) : undefined;
  if (!wsSrc) {
    wsSrc = ext.worksheets()[0];
  }
  if (!wsSrc) {
    ext.close();
    console.warn(`[Export] source sheet "${destSheetBaseName}" not added: no worksheet in ${p}.`);
    return;
  }
  const adapter = wsSrc;
  const original = ext.original;
  // ExcelJS can only read zip-based workbooks; .xls / .csv uploads use the plain-sheet path instead.
  // Parsing starts now (shared cache => once per file) so the sequential sheet writes below don't wait on it.
  const prefetch = original && isZipBuffer(original) ? loadOriginal(original, wb.cache) : null;
  prefetch?.catch(() => undefined);
  wb.ops.push(async () => {
    try {
      const sheetName = uniqueSheetName(existingNames(wb), destSheetBaseName);
      if (prefetch) {
        try {
          const book = await prefetch;
          const srcSheet = book.getWorksheet(adapter.name) ?? book.worksheets[0];
          if (srcSheet) {
            try {
              copySheetAsUploaded(wb.wb, sheetName, srcSheet, adapter);
              return;
            } catch (copyErr) {
              console.warn('[Export] exact sheet copy failed, using plain copy', sheetName, copyErr);
              const partial = wb.wb.getWorksheet(sheetName);
              if (partial) {
                wb.wb.removeWorksheet(partial.id);
              }
            }
          }
        } catch (loadErr) {
          console.warn('[Export] could not parse uploaded file, using plain copy', sheetName, loadErr);
        }
      }
      addPlainSheet(wb.wb, sheetName, adapter);
    } finally {
      ext.close();
    }
  });
}

function isZipBuffer(buf: ArrayBuffer): boolean {
  if (buf.byteLength < 4) {
    return false;
  }
  const head = new Uint8Array(buf, 0, 2);
  return head[0] === 0x50 && head[1] === 0x4b;
}

function copyExternalFolderSheetsAsIs(
  runtime: WorkbookRuntime,
  wb: ExportCtx,
  folderPath: string,
  sourceSheetName: string,
  destSheetBaseName: string,
): void {
  if (!runtime.fs?.directoryExists(folderPath)) {
    return;
  }
  const files = runtime.fs.listExcelFilesInDirectory(folderPath);
  files.forEach((filePath, idx) => {
    const base = idx === 0 ? destSheetBaseName : `${destSheetBaseName}_${sanitizeSheetName(filePath.split(/[/\\]/).pop() ?? 'file')}`;
    copyExternalSheetAsIs(runtime, wb, filePath, sourceSheetName, base.slice(0, 31));
  });
}

/** Same source attachments as VBA AppendExportSourceSheets_Main (Main_Filter paths). */
export function appendExportSourceSheetsMain(
  runtime: WorkbookRuntime,
  wb: ExportCtx,
  wsMain: WorksheetAdapter,
  validationKey: string,
): void {
  const key = validationKey.toLowerCase();
  const mainPath = (row: number, col: string) => cleanTrim(String(wsMain.getCol(row, col) ?? ''));
  switch (key) {
    case 'property':
      copyExternalFolderSheetsAsIs(runtime, wb, mainPath(5, 'D'), '', 'Compliance');
      copyExternalSheetAsIs(runtime, wb, mainPath(5, 'L'), '', 'Voyager_Report');
      break;
    case 'building':
      copyExternalFolderSheetsAsIs(runtime, wb, mainPath(8, 'D'), 'Building Info', 'Compliance');
      copyExternalSheetAsIs(runtime, wb, mainPath(8, 'L'), '', 'Voyager_Report');
      break;
    case 'unittype':
      copyExternalFolderSheetsAsIs(runtime, wb, mainPath(14, 'D'), 'AMI & Unit Type Mapping', 'AMI_UnitType_Mapping');
      copyExternalSheetAsIs(runtime, wb, mainPath(11, 'L'), '', 'Voyager_Report');
      break;
    default:
      break;
  }
}

export function appendExportSourceSheetsFilter(
  runtime: WorkbookRuntime,
  wb: ExportCtx,
  wsFilter: WorksheetAdapter,
  validationKey: string,
): void {
  const key = validationKey.toLowerCase();
  switch (key) {
    case 'unit':
      copyExternalSheetAsIs(runtime, wb, readFilterPath(runtime, wsFilter, 8, 'D'), 'AMI & Unit Type Mapping', 'AMI_UnitType_Mapping');
      copyExternalSheetAsIs(runtime, wb, readFilterPath(runtime, wsFilter, 8, 'L'), '', 'Voyager_Report');
      break;
    case 'resident':
      copyExternalSheetAsIs(runtime, wb, readFilterPath(runtime, wsFilter, 11, 'D'), '', 'Compliance');
      {
        const p = readFilterPath(runtime, wsFilter, 14, 'D');
        if (pathExists(runtime, p)) {
          copyExternalSheetAsIs(runtime, wb, p, '', 'Compliance_Contact_Level');
        }
      }
      copyExternalSheetAsIs(runtime, wb, readFilterPath(runtime, wsFilter, 11, 'L'), '', 'Voyager_Report');
      break;
    case 'roommate':
      copyExternalSheetAsIs(runtime, wb, readFilterPath(runtime, wsFilter, 17, 'D'), '', 'Compliance');
      copyExternalSheetAsIs(runtime, wb, readFilterPath(runtime, wsFilter, 17, 'L'), '', 'Voyager_Report');
      break;
    case 'leasecharges':
      copyExternalSheetAsIs(runtime, wb, readFilterPath(runtime, wsFilter, 20, 'D'), '', 'Compliance');
      {
        const p = readFilterPath(runtime, wsFilter, 23, 'D');
        if (pathExists(runtime, p)) {
          copyExternalSheetAsIs(runtime, wb, p, '', 'Compliance_SSN');
        }
      }
      copyExternalSheetAsIs(runtime, wb, readFilterPath(runtime, wsFilter, 20, 'L'), '', 'Voyager_Report');
      break;
    case 'secdep':
      copyExternalSheetAsIs(runtime, wb, readFilterPath(runtime, wsFilter, 26, 'D'), '', 'Compliance');
      copyExternalSheetAsIs(runtime, wb, readFilterPath(runtime, wsFilter, 26, 'L'), '', 'Voyager_Report');
      break;
    case 'chargeprepay':
      copyExternalSheetAsIs(runtime, wb, readFilterMergedPath(runtime, wsFilter, 29, 'D'), '', 'Compliance');
      copyExternalSheetAsIs(runtime, wb, readFilterMergedPath(runtime, wsFilter, 29, 'L'), '', 'Voyager_Report');
      break;
    default:
      break;
  }
}

function moduleIdForSheetName(sheetName: string): string | undefined {
  return REALPAGE_MODULE_SHEET_LAYOUTS.find((l) => l.sheetName === sheetName)?.moduleId;
}

function rowHasDataFrom(ws: WorksheetAdapter, startRow: number, sheetName: string): boolean {
  const moduleId = moduleIdForSheetName(sheetName);
  if (moduleId) {
    return moduleSheetHasData(ws, moduleId);
  }
  return ws.countAFromRow(startRow) > 0;
}

function appendMainValidationSheets(
  runtime: WorkbookRuntime,
  wb: ExportCtx,
  selectedFlags: MainExportSelectedFlags,
): boolean {
  const wsMain = runtime.getSheet('Main_Filter');
  let sheetCopied = false;

  if (selectedFlags.property) {
    const ws = runtime.tryGetSheet('Property');
    if (ws && rowHasDataFrom(ws, 7, 'Property')) {
      appendSheet(wb, ws, 'Property');
      appendExportSourceSheetsMain(runtime, wb, wsMain, 'property');
      sheetCopied = true;
    }
  }
  if (selectedFlags.building) {
    const ws = runtime.tryGetSheet('Building');
    if (ws && rowHasDataFrom(ws, 7, 'Building')) {
      appendSheet(wb, ws, 'Building');
      appendExportSourceSheetsMain(runtime, wb, wsMain, 'building');
      sheetCopied = true;
    }
  }
  if (selectedFlags.unitType) {
    const ws = runtime.tryGetSheet('Unit Type');
    if (ws && rowHasDataFrom(ws, 7, 'Unit Type')) {
      appendSheet(wb, ws, 'Unit Type');
      appendExportSourceSheetsMain(runtime, wb, wsMain, 'unittype');
      sheetCopied = true;
    }
  }

  return sheetCopied;
}

function appendFilterValidationSheets(
  runtime: WorkbookRuntime,
  wb: ExportCtx,
  selectedFlags: FilterExportSelectedFlags,
): boolean {
  const wsFilter = runtime.getSheet('Filter');
  let sheetCopied = false;

  if (selectedFlags.unit) {
    const ws = runtime.tryGetSheet('Unit');
    if (ws && rowHasDataFrom(ws, 7, 'Unit')) {
      appendSheet(wb, ws, 'Unit');
      appendExportSourceSheetsFilter(runtime, wb, wsFilter, 'unit');
      sheetCopied = true;
    }
  }
  if (selectedFlags.resident) {
    const ws = runtime.tryGetSheet('Resident');
    if (ws && rowHasDataFrom(ws, 7, 'Resident')) {
      appendSheet(wb, ws, 'Resident');
      appendExportSourceSheetsFilter(runtime, wb, wsFilter, 'resident');
      sheetCopied = true;
    }
  }
  if (selectedFlags.roommate) {
    const ws = runtime.tryGetSheet('Roommate');
    if (ws && rowHasDataFrom(ws, 7, 'Roommate')) {
      appendSheet(wb, ws, 'Roommate');
      appendExportSourceSheetsFilter(runtime, wb, wsFilter, 'roommate');
      sheetCopied = true;
    }
  }
  if (selectedFlags.leaseCharges) {
    const ws = runtime.tryGetSheet('Lease Charges');
    if (ws && rowHasDataFrom(ws, 7, 'Lease Charges')) {
      appendSheet(wb, ws, 'Lease Charges');
      appendExportSourceSheetsFilter(runtime, wb, wsFilter, 'leasecharges');
      sheetCopied = true;
    }
  }
  if (selectedFlags.secDep) {
    const ws = runtime.tryGetSheet('Security Deposit');
    if (ws && rowHasDataFrom(ws, 7, 'Security Deposit')) {
      appendSheet(wb, ws, 'Security Deposit');
      appendExportSourceSheetsFilter(runtime, wb, wsFilter, 'secdep');
      sheetCopied = true;
    }
  }
  if (selectedFlags.chargePrepay) {
    const ws = runtime.tryGetSheet('Charge & Prepay');
    if (ws && rowHasDataFrom(ws, 7, 'Charge & Prepay')) {
      appendSheet(wb, ws, 'Charge & Prepay');
      appendExportSourceSheetsFilter(runtime, wb, wsFilter, 'chargeprepay');
      sheetCopied = true;
    }
  }

  return sheetCopied;
}

export async function exportSelectedSheetsMain(
  runtime: WorkbookRuntime,
  selectedFlags: MainExportSelectedFlags,
): Promise<ExportSelectedSheetsResult> {
  const ctx = createExportCtx();
  const sheetCopied = appendMainValidationSheets(runtime, ctx, selectedFlags);
  return finalizeExportWorkbook(ctx, sheetCopied);
}

export async function exportSelectedSheetsFilter(
  runtime: WorkbookRuntime,
  selectedFlags: FilterExportSelectedFlags,
): Promise<ExportSelectedSheetsResult> {
  const ctx = createExportCtx();
  const sheetCopied = appendFilterValidationSheets(runtime, ctx, selectedFlags);
  return finalizeExportWorkbook(ctx, sheetCopied);
}

/** One workbook — same outcome as running Main_Filter and Filter export in Excel for selected modules. */
export async function exportSelectedWorkbook(
  runtime: WorkbookRuntime,
  mainFlags: MainExportSelectedFlags,
  filterFlags: FilterExportSelectedFlags,
  sharedCache?: OriginalCache,
): Promise<ExportSelectedSheetsResult> {
  const ctx = createExportCtx(sharedCache);
  const mainCopied = appendMainValidationSheets(runtime, ctx, mainFlags);
  const filterCopied = appendFilterValidationSheets(runtime, ctx, filterFlags);
  return finalizeExportWorkbook(ctx, mainCopied || filterCopied);
}

async function finalizeExportWorkbook(ctx: ExportCtx, sheetCopied: boolean): Promise<ExportSelectedSheetsResult> {
  if (!sheetCopied) {
    return {
      ok: false,
      message:
        'No sheets were exported.\nEither no checkboxes were selected or the selected sheets contain no data.',
    };
  }

  // Sequential on purpose: each op reserves its unique sheet name when it runs, so concurrent ops
  // can never pick the same name (duplicate worksheet names corrupt / abort the workbook).
  for (const op of ctx.ops) {
    await op();
  }
  const buffer = await ctx.wb.xlsx.writeBuffer();
  const blob = new Blob([buffer as ArrayBuffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  if (blob.size === 0) {
    return { ok: false, message: 'Export produced an empty file. Please re-run validation and try again.' };
  }
  return { ok: true, blob };
}

const MODULE_TO_MAIN_FLAGS: Record<string, keyof MainExportSelectedFlags> = {
  property: 'property',
  building: 'building',
  'unit-type': 'unitType',
};

const MODULE_TO_FILTER_FLAGS: Record<string, keyof FilterExportSelectedFlags> = {
  unit: 'unit',
  resident: 'resident',
  roommate: 'roommate',
  'lease-charges': 'leaseCharges',
  'security-deposit': 'secDep',
  'charge-prepay': 'chargePrepay',
};

export function exportFlagsFromModuleIds(moduleIds: string[]): {
  main: MainExportSelectedFlags;
  filter: FilterExportSelectedFlags;
} {
  const main: MainExportSelectedFlags = {};
  const filter: FilterExportSelectedFlags = {};
  for (const id of moduleIds) {
    const mk = MODULE_TO_MAIN_FLAGS[id];
    if (mk) {
      main[mk] = true;
    }
    const fk = MODULE_TO_FILTER_FLAGS[id];
    if (fk) {
      filter[fk] = true;
    }
  }
  return { main, filter };
}
