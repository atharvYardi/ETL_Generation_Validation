import { Injectable } from '@angular/core';
import { getModuleDefinition } from './module-slot.registry';
import type { ValidationProperty } from '../models/property-batch.models';
import type { WorkbookRuntime } from './workbook-runtime';
import { cleanTrim, colLetterToIndex } from '../utils/excel-common';
import {
  supportsClientValidationExport,
  type ClientValidationEditableField,
  type ClientValidationReportRow,
} from '../models/client-validation-report.models';
import { extractClientReportRows } from '../utils/client-validation-report.data';
import { exportSecurityDepositClientValidationReport } from '../utils/client-validation-report-export.security-deposit';
import { exportLeaseChargesClientValidationReport } from '../utils/client-validation-report-export.lease-charges';
import { exportChargePrepayClientValidationReport } from '../utils/client-validation-report-export.charge-prepay';
import * as ExcelJSNs from 'exceljs';
import type { Worksheet } from 'exceljs';
import {
  assertValidXlsxBuffer,
  writeWorkbookBuffer,
  type ClientExportStats,
} from '../utils/client-validation-report-export.common';
import { copySheetAsUploaded, createExportWorkbook } from '../utils/excel-export';
import { REALPAGE_MODULE_SHEET_LAYOUTS } from '../utils/module-sheet-layouts';
import { refreshSecurityDepositValidation } from './macros/sec-dep-filter.macro';
import { refreshLeaseChargesValidationFormulas } from './macros/lease-charges.macro';
import type { CellValue, WorksheetAdapter } from '../utils/worksheet-adapter';

const ExcelJS: typeof ExcelJSNs = ((ExcelJSNs as unknown as { default?: typeof ExcelJSNs }).default ??
  ExcelJSNs) as typeof ExcelJSNs;

/** One line of the summary sheet of an all-properties export. */
export interface AllPropertiesExportRow {
  order: number;
  code: string;
  name: string;
  sheetName: string;
  uiRows: number;
  exportedRows: number;
  status: 'Exported' | 'Partial' | 'Skipped' | 'Failed';
  message: string;
}

/** Valid, unique Excel sheet name (max 31 chars, none of : \ / ? * [ ], not "History"). */
export function uniqueSheetName(base: string, used: Set<string>): string {
  let name = base.replace(/[:\\/?*[\]]/g, '_').replace(/^'+|'+$/g, '').trim() || 'Property';
  name = name.slice(0, 31);
  if (name.toLowerCase() === 'history') {
    name = 'History_';
  }
  let candidate = name;
  for (let n = 2; used.has(candidate.toLowerCase()); n++) {
    const suffix = `_${n}`;
    candidate = name.slice(0, 31 - suffix.length) + suffix;
  }
  used.add(candidate.toLowerCase());
  return candidate;
}

const SUMMARY_FILL: Record<AllPropertiesExportRow['status'], string> = {
  Exported: 'FFC6EFCE',
  Partial: 'FFFFEB9C',
  Skipped: 'FFD9D9D9',
  Failed: 'FFFFC7CE',
};

function fillSummarySheet(ws: Worksheet, rows: AllPropertiesExportRow[], label: string): void {
  ws.views = [{ state: 'frozen', ySplit: 3 }];
  ws.getCell(1, 1).value = `Client Validation Report — ${label} — all properties`;
  ws.getCell(1, 1).font = { name: 'Arial', size: 12, bold: true };
  const headers = ['#', 'Property', 'Name', 'Sheet', 'Rows in report', 'Rows exported', 'Status', 'Notes'];
  headers.forEach((h, i) => {
    const cell = ws.getCell(3, i + 1);
    cell.value = h;
    cell.font = { name: 'Arial', size: 9, bold: true };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE7E6E6' } };
    cell.border = { top: { style: 'thin' }, bottom: { style: 'thin' } };
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
  });
  rows.forEach((r, idx) => {
    const values: (string | number)[] = [r.order, r.code, r.name, r.sheetName, r.uiRows, r.exportedRows, r.status, r.message];
    values.forEach((v, i) => {
      const cell = ws.getCell(4 + idx, i + 1);
      cell.value = v;
      cell.font = { name: 'Arial', size: 9 };
      cell.alignment = { vertical: 'middle', horizontal: i >= 4 && i <= 5 ? 'right' : 'left' };
      if (i === 6) {
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: SUMMARY_FILL[r.status] } };
      }
      // Link to the property's sheet.
      if (i === 3 && r.sheetName) {
        cell.value = { text: r.sheetName, hyperlink: `#'${r.sheetName}'!A1` };
        cell.font = { name: 'Arial', size: 9, color: { argb: 'FF0563C1' }, underline: true };
      }
    });
  });
  [5, 16, 34, 20, 15, 15, 12, 80].forEach((w, i) => (ws.getColumn(i + 1).width = w));
  ws.pageSetup = { orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 };
}

function slotKeyForSource(moduleId: string, platformId: 'realpage' | 'bostonpost'): string {
  const mod = getModuleDefinition(moduleId, platformId);
  if (!mod) {
    return '';
  }
  return `${moduleId}:${mod.sheet}:${mod.sourceRow}${mod.sourceCol}`;
}

function basename(path: string): string {
  const norm = path.replace(/\\/g, '/');
  const i = norm.lastIndexOf('/');
  return i >= 0 ? norm.slice(i + 1) : norm;
}

@Injectable({ providedIn: 'root' })
export class ClientValidationReportService {
  private readonly rowCache = new Map<string, ClientValidationReportRow[]>();

  clearRowCache(): void {
    this.rowCache.clear();
  }

  rowsForModule(
    runtime: WorkbookRuntime | null,
    moduleId: string,
    revision = 0,
  ): ClientValidationReportRow[] {
    if (!runtime) {
      return [];
    }
    const cacheKey = `${revision}:${moduleId}`;
    const hit = this.rowCache.get(cacheKey);
    if (hit) {
      return hit;
    }
    const layout = REALPAGE_MODULE_SHEET_LAYOUTS.find((l) => l.moduleId === moduleId);
    if (!layout) {
      return [];
    }
    const ws = runtime.tryGetSheet(layout.sheetName);
    const rows = extractClientReportRows(moduleId, ws ?? null, runtime.tryGetSheet('Config') ?? null);
    this.rowCache.set(cacheKey, rows);
    return rows;
  }

  async exportClientReport(
    runtime: WorkbookRuntime,
    property: ValidationProperty | null,
    moduleId: string,
    /** Rows already shown in the grid; reused so the export never re-runs the validation extraction. */
    precomputedRows?: ClientValidationReportRow[],
  ): Promise<{ buffer: ArrayBuffer; fileName: string; stats: ClientExportStats }> {
    const startedAt = performance.now();
    const log = (stage: string, extra?: unknown): void => {
      console.info(`[ClientValidationReport] ${moduleId}: ${stage}`, extra ?? '');
    };
    log('export started', { rows: precomputedRows?.length ?? 'recomputed' });
    if (!supportsClientValidationExport(moduleId)) {
      throw new Error('Client-format export is not configured for this module yet.');
    }

    const layout = REALPAGE_MODULE_SHEET_LAYOUTS.find((l) => l.moduleId === moduleId);
    if (!layout) {
      throw new Error('Unknown module.');
    }
    const wsVal = runtime.tryGetSheet(layout.sheetName);
    if (!wsVal) {
      throw new Error('Validation sheet is empty. Run validation first.');
    }

    const mod = getModuleDefinition(moduleId, runtime.platformId);
    if (!mod) {
      throw new Error('Module definition missing.');
    }

    const filterPath = cleanTrim(runtime.getSheet(mod.sheet).get(mod.sourceRow, colLetterToIndex(mod.sourceCol)));
    let sourceBuffer: ArrayBuffer;
    try {
      sourceBuffer = await this.resolveSourceBuffer(runtime, property, moduleId, filterPath);
    } catch (err) {
      console.error('[ClientValidationReport] could not read the original client file', {
        moduleId,
        filterPath,
        err,
      });
      throw err;
    }
    log('source file loaded', { filterPath, bytes: sourceBuffer.byteLength });

    let buffer: ArrayBuffer;
    const base =
      property?.code?.trim() ||
      property?.name?.trim() ||
      'Property';
    const safeBase = base.replace(/[^\w.-]+/g, '_');

    const stats: ClientExportStats = { uiRows: 0, exportedRows: 0, missingRows: [] };
    try {
      if (moduleId === 'security-deposit') {
        buffer = await exportSecurityDepositClientValidationReport(sourceBuffer, wsVal, precomputedRows, stats);
      } else if (moduleId === 'lease-charges') {
        buffer = await exportLeaseChargesClientValidationReport(sourceBuffer, wsVal, precomputedRows, stats);
      } else if (moduleId === 'charge-prepay') {
        buffer = await exportChargePrepayClientValidationReport(
          sourceBuffer,
          wsVal,
          runtime.tryGetSheet('Config') ?? null,
          precomputedRows,
          stats,
        );
      } else {
        throw new Error('Client-format export is not configured for this module yet.');
      }
      assertValidXlsxBuffer(buffer);
    } catch (err) {
      console.error('[ClientValidationReport] export generation failed', {
        moduleId,
        filterPath,
        error: err instanceof Error ? { message: err.message, stack: err.stack } : err,
      });
      throw err instanceof Error
        ? new Error(`Could not generate the client report: ${err.message}`)
        : new Error('Could not generate the client report.');
    }
    log('file generated', {
      bytes: buffer.byteLength,
      ms: Math.round(performance.now() - startedAt),
      uiRows: stats.uiRows,
      exportedRows: stats.exportedRows,
    });
    if (stats.missingRows.length > 0) {
      console.warn(
        `[ClientValidationReport] ${moduleId}: ${stats.missingRows.length} of ${stats.uiRows} grid row(s) ` +
          'were not found in the client file',
        stats.missingRows.slice(0, 25),
      );
    }

    const fileName = `${safeBase}_${this.fileSuffix(moduleId)}_ClientValidationReport.xlsx`;
    return { buffer, fileName, stats };
  }

  private fileSuffix(moduleId: string): string {
    return moduleId === 'security-deposit'
      ? 'SecurityDeposit'
      : moduleId === 'lease-charges'
        ? 'LeaseCharges'
        : 'ChargePrepay';
  }

  /** Rows of one property's runtime, computed fresh (the grid cache is keyed per revision, not per property). */
  computeRows(runtime: WorkbookRuntime, moduleId: string): ClientValidationReportRow[] {
    const layout = REALPAGE_MODULE_SHEET_LAYOUTS.find((l) => l.moduleId === moduleId);
    if (!layout) {
      return [];
    }
    return extractClientReportRows(
      moduleId,
      runtime.tryGetSheet(layout.sheetName) ?? null,
      runtime.tryGetSheet('Config') ?? null,
    );
  }

  /**
   * One workbook for several properties: a summary sheet first, then one sheet per property (in the given
   * order) holding that property's client report. A property that fails is logged with its code and listed
   * on the summary; the remaining properties are still exported.
   */
  async exportAllPropertiesClientReport(
    properties: ValidationProperty[],
    moduleId: string,
    loadRuntime: (property: ValidationProperty) => Promise<WorkbookRuntime | null>,
    onProgress?: (done: number, total: number, label: string) => void,
  ): Promise<{ buffer: ArrayBuffer; fileName: string; summary: AllPropertiesExportRow[] }> {
    if (!supportsClientValidationExport(moduleId)) {
      throw new Error('Client-format export is not configured for this module yet.');
    }
    if (properties.length === 0) {
      throw new Error('There are no properties to export.');
    }
    const startedAt = performance.now();
    const out = createExportWorkbook();
    // Created first so it is the first tab; filled once every property has been processed.
    const summarySheet = out.addWorksheet('Summary');
    const usedNames = new Set<string>(['summary']);
    const summary: AllPropertiesExportRow[] = [];

    for (let i = 0; i < properties.length; i++) {
      const property = properties[i];
      const code = property.code?.trim() || property.name;
      const row: AllPropertiesExportRow = {
        order: i + 1,
        code,
        name: property.name,
        sheetName: '',
        uiRows: 0,
        exportedRows: 0,
        status: 'Failed',
        message: '',
      };
      summary.push(row);
      onProgress?.(i, properties.length, code);
      try {
        const runtime = await loadRuntime(property);
        if (!runtime) {
          row.status = 'Skipped';
          row.message = 'No validation data in memory for this property. Run validation first.';
          console.warn(`[ClientValidationReport] all-properties: ${code} skipped — no runtime`);
          continue;
        }
        const rows = this.computeRows(runtime, moduleId);
        row.uiRows = rows.length;
        if (rows.length === 0) {
          row.status = 'Skipped';
          row.message = 'No client report rows (module not validated for this property).';
          console.warn(`[ClientValidationReport] all-properties: ${code} skipped — no rows`);
          continue;
        }
        const single = await this.exportClientReport(runtime, property, moduleId, rows);
        const book = new ExcelJS.Workbook();
        await book.xlsx.load(single.buffer);
        const src = book.worksheets[0];
        if (!src) {
          throw new Error('The generated property workbook has no sheet.');
        }
        row.sheetName = uniqueSheetName(code, usedNames);
        copySheetAsUploaded(out, row.sheetName, src);
        const dest = out.getWorksheet(row.sheetName);
        if (dest && src.pageSetup) {
          dest.pageSetup = JSON.parse(JSON.stringify(src.pageSetup)) as typeof dest.pageSetup;
        }
        row.exportedRows = single.stats.exportedRows;
        row.status = single.stats.missingRows.length > 0 ? 'Partial' : 'Exported';
        row.message =
          single.stats.missingRows.length > 0
            ? `${single.stats.missingRows.length} of ${rows.length} row(s) not found in the client file.`
            : '';
      } catch (err) {
        row.status = 'Failed';
        row.message = err instanceof Error ? err.message : String(err);
        console.error(`[ClientValidationReport] all-properties: property ${code} failed`, err);
      }
      // Give the browser a chance to paint / stay responsive between properties.
      await new Promise<void>((resolve) => setTimeout(resolve, 0));
    }
    onProgress?.(properties.length, properties.length, '');

    const exported = summary.filter((s) => s.sheetName !== '');
    if (exported.length === 0) {
      const detail = summary
        .slice(0, 3)
        .map((s) => `${s.code}: ${s.message}`)
        .join('; ');
      throw new Error(`No property could be exported. ${detail}`);
    }

    fillSummarySheet(summarySheet, summary, this.fileSuffix(moduleId));
    const buffer = await writeWorkbookBuffer(out);
    assertValidXlsxBuffer(buffer);
    console.info(`[ClientValidationReport] all-properties ${moduleId}: workbook ready`, {
      properties: properties.length,
      sheets: exported.length,
      failed: summary.filter((s) => s.status === 'Failed').length,
      skipped: summary.filter((s) => s.status === 'Skipped').length,
      bytes: buffer.byteLength,
      ms: Math.round(performance.now() - startedAt),
    });
    return {
      buffer,
      fileName: `AllProperties_${this.fileSuffix(moduleId)}_ClientValidationReport.xlsx`,
      summary,
    };
  }

  private async resolveSourceBuffer(
    runtime: WorkbookRuntime,
    property: ValidationProperty | null,
    moduleId: string,
    filterPath: string,
  ): Promise<ArrayBuffer> {
    const candidates = [filterPath, basename(filterPath)].filter((p) => cleanTrim(p) !== '');

    for (const p of candidates) {
      const upload = runtime.resolveUpload?.(p);
      if (upload) {
        return upload.arrayBuffer();
      }
      if (runtime.fs?.fileExists(p)) {
        const external = runtime.fs.openWorkbook(p);
        try {
          if (external.original) {
            return external.original;
          }
        } finally {
          external.close();
        }
      }
    }

    if (property) {
      const key = slotKeyForSource(moduleId, runtime.platformId);
      const meta = property.uploads[key];
      if (meta && !Array.isArray(meta) && meta.valid) {
        return meta.file.arrayBuffer();
      }
      const wanted = basename(filterPath).toLowerCase();
      for (const entry of Object.values(property.uploads)) {
        if (Array.isArray(entry) || !entry.valid) {
          continue;
        }
        if (entry.file.name.toLowerCase() === wanted) {
          return entry.file.arrayBuffer();
        }
      }
    }

    throw new Error(
      'Original client report file is not available. Re-upload the source report on Setup, then run validation again.',
    );
  }

  applyCellEdit(
    runtime: WorkbookRuntime,
    moduleId: string,
    row: ClientValidationReportRow,
    field: ClientValidationEditableField,
    value: string,
  ): void {
    this.rowCache.clear();
    if (moduleId === 'security-deposit') {
      this.applySecurityDepositCellEdit(runtime, row, field, value);
      refreshSecurityDepositValidation(runtime);
      return;
    }
    if (moduleId === 'lease-charges') {
      this.applyLeaseChargesCellEdit(runtime, row, field, value);
      refreshLeaseChargesValidationFormulas(runtime);
      return;
    }
    if (moduleId === 'charge-prepay') {
      this.applyChargePrepayCellEdit(runtime, row, field, value);
    }
  }

  private coerceCell(v: string, asNumber = false): CellValue {
    const t = v.trim();
    if (t === '') {
      return '';
    }
    if (asNumber && /^-?\d+(\.\d+)?$/.test(t)) {
      return Number(t);
    }
    return v;
  }

  private applySecurityDepositCellEdit(
    runtime: WorkbookRuntime,
    row: ClientValidationReportRow,
    field: ClientValidationEditableField,
    value: string,
  ): void {
    const ws = runtime.getSheet('Security Deposit');
    const sr = row.sourceSheetRow;
    const colH = colLetterToIndex('H');
    const colI = colLetterToIndex('I');
    const colJ = colLetterToIndex('J');
    const colK = colLetterToIndex('K');
    const colF = colLetterToIndex('F');
    const colM = colLetterToIndex('M');
    const colN = colLetterToIndex('N');
    const colO = colLetterToIndex('O');
    const colP = colLetterToIndex('P');

    let voyRow = row.voyagerSheetRow;
    const tCode = cleanTrim(ws.get(sr, colK));
    if (voyRow < 7 && tCode) {
      voyRow = this.findVoyagerRowByCode(ws, tCode, colN);
    }

    switch (field) {
      case 'sourceUnit':
        runtime.setDataCell('Security Deposit', sr, colH, this.coerceCell(value));
        break;
      case 'personName':
        runtime.setDataCell('Security Deposit', sr, colI, this.coerceCell(value));
        break;
      case 'balanceOnHand':
        runtime.setDataCell('Security Deposit', sr, colJ, this.coerceCell(value, true));
        break;
      case 'voyagerTenantCode':
        runtime.setDataCell('Security Deposit', sr, colK, this.coerceCell(value));
        break;
      case 'comments':
        ws.set(sr, colF, this.coerceCell(value));
        break;
      case 'voyagerUnit':
        if (voyRow >= 7) {
          runtime.setDataCell('Security Deposit', voyRow, colM, this.coerceCell(value));
        }
        break;
      case 'voyagerPersonName':
        if (voyRow >= 7) {
          runtime.setDataCell('Security Deposit', voyRow, colO, this.coerceCell(value));
        }
        break;
      case 'voyagerBalanceOnHand':
        if (voyRow >= 7) {
          runtime.setDataCell('Security Deposit', voyRow, colP, this.coerceCell(value, true));
        }
        break;
      default:
        break;
    }
  }

  private applyLeaseChargesCellEdit(
    runtime: WorkbookRuntime,
    row: ClientValidationReportRow,
    field: ClientValidationEditableField,
    value: string,
  ): void {
    const ws = runtime.getSheet('Lease Charges');
    const sr = row.sourceSheetRow;
    const colI = colLetterToIndex('I');
    const colJ = colLetterToIndex('J');
    const colL = colLetterToIndex('L');
    const colN = colLetterToIndex('N');
    const colO = colLetterToIndex('O');
    const colQ = colLetterToIndex('Q');
    const colG = colLetterToIndex('G');
    const colK = colLetterToIndex('K');
    const colP = colLetterToIndex('P');
    const colZ = colLetterToIndex('Z');
    const sheet = 'Lease Charges';
    const srcRows = row.sourceSheetRows?.length ? row.sourceSheetRows : [sr];
    const voyRows = row.voyagerSheetRows ?? [];

    /** Client Rent / Subsidy: edit the charge row; fill a blank placeholder row if the charge isn't there yet. */
    const setSourceAmount = (existingRow: number | undefined, label: string, code: string): void => {
      const target =
        existingRow && existingRow >= 7
          ? existingRow
          : cleanTrim(ws.get(sr, colK)) === ''
            ? sr
            : 0;
      if (target === 0) {
        return;
      }
      if (!existingRow) {
        runtime.setDataCell(sheet, target, colK, label);
        runtime.setDataCell(sheet, target, colZ, code);
      }
      runtime.setDataCell(sheet, target, colL, this.coerceCell(value, true));
    };

    /** Voyager RENT / SUBRNT amount: edit the charge row, or add one under the same unit / resident. */
    const setVoyagerAmount = (existingRow: number | undefined, code: string): void => {
      if (existingRow && existingRow >= 7) {
        runtime.setDataCell(sheet, existingRow, colQ, this.coerceCell(value, true));
        return;
      }
      if (value.trim() === '') {
        return;
      }
      const next =
        Math.max(ws.lastUsedRowInCol(colN), ws.lastUsedRowInCol(colO), ws.lastUsedRowInCol(colP), 6) + 1;
      runtime.setDataCell(sheet, next, colN, this.coerceCell(row.voyagerUnit || row.sourceUnit));
      runtime.setDataCell(sheet, next, colO, this.coerceCell(row.voyagerPersonName || row.personName));
      runtime.setDataCell(sheet, next, colP, code);
      runtime.setDataCell(sheet, next, colQ, this.coerceCell(value, true));
    };

    switch (field) {
      case 'sourceUnit':
        for (const r of srcRows) {
          runtime.setDataCell(sheet, r, colI, this.coerceCell(value));
        }
        break;
      case 'personName':
        for (const r of srcRows) {
          runtime.setDataCell(sheet, r, colJ, this.coerceCell(value));
        }
        break;
      case 'rent':
        setSourceAmount(row.rentSheetRow, 'Rent', 'RENT');
        break;
      case 'subsidy':
        setSourceAmount(row.subsidySheetRow, 'Subsidy', 'SUBRNT');
        break;
      case 'voyagerUnit':
        for (const r of voyRows) {
          runtime.setDataCell(sheet, r, colN, this.coerceCell(value));
        }
        break;
      case 'voyagerPersonName':
        for (const r of voyRows) {
          runtime.setDataCell(sheet, r, colO, this.coerceCell(value));
        }
        break;
      case 'voyagerRent':
        setVoyagerAmount(row.voyagerRentRow, 'RENT');
        break;
      case 'voyagerSubsidyAmount':
        setVoyagerAmount(row.voyagerSubsidyRow, 'SUBRNT');
        break;
      case 'comments':
        // Manual comment is kept in column G; clearing it restores the generated comment.
        for (const r of srcRows) {
          ws.set(r, colG, r === sr ? this.coerceCell(value) : '');
        }
        break;
      default:
        break;
    }
  }

  private applyChargePrepayCellEdit(
    runtime: WorkbookRuntime,
    row: ClientValidationReportRow,
    field: ClientValidationEditableField,
    value: string,
  ): void {
    const ws = runtime.getSheet('Charge & Prepay');
    const sr = row.sourceSheetRow;
    const voyRow = row.voyagerSheetRow;
    switch (field) {
      case 'sourceUnit':
        ws.set(sr, 8, this.coerceCell(value));
        break;
      case 'personName':
        ws.set(sr, 9, this.coerceCell(value));
        break;
      case 'chargeLabel':
        ws.set(sr, 10, this.coerceCell(value));
        break;
      case 'amount':
        ws.set(sr, 11, this.coerceCell(value, true));
        break;
      // Voyager cells belong to the Voyager record shown on this row (0 = no Voyager record: nothing to edit).
      case 'voyagerUnit':
        if (voyRow > 0) {
          ws.set(voyRow, 13, this.coerceCell(value));
        }
        break;
      case 'voyagerPersonName':
        if (voyRow > 0) {
          ws.set(voyRow, 14, this.coerceCell(value));
        }
        break;
      case 'voyagerChargeLabel':
        if (voyRow > 0) {
          ws.set(voyRow, 16, this.coerceCell(value));
        }
        break;
      case 'voyagerAmount':
        if (voyRow > 0) {
          ws.set(voyRow, 17, this.coerceCell(value, true));
        }
        break;
      case 'voyagerCurrentAmount':
        if (voyRow > 0) {
          ws.set(voyRow, 19, this.coerceCell(value.replace(/^\((.*)\)$/, '-$1').replace(/,/g, ''), true));
        }
        break;
      case 'comments':
        ws.set(sr, colLetterToIndex('F'), this.coerceCell(value));
        break;
      default:
        break;
    }
  }

  private findVoyagerRowByCode(
    ws: WorksheetAdapter,
    code: string,
    colN: number,
  ): number {
    const last = ws.lastUsedRowInCol(colN);
    for (let r = 7; r <= last; r++) {
      if (cleanTrim(ws.get(r, colN)) === code) {
        return r;
      }
    }
    return 0;
  }
}
