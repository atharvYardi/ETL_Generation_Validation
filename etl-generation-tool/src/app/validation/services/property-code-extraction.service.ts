import { Injectable } from '@angular/core';
import * as XLSX from 'xlsx';
import { cleanTrim } from '../utils/excel-common';
import { extractPropertyCodeFromFileName } from '../utils/property-matrix-import';
import { resolveSourcePropertyCode } from './macros/unit-type.macro';
import { WorksheetAdapter, type CellValue } from '../utils/worksheet-adapter';
import type { UploadedFileMeta, ValidationProperty } from '../models/property-batch.models';
import { buildingComplianceSlotKey, propertyMatrixSlotKey } from './module-slot.registry';

export type PropertyMappingStatus =
  | 'matched'
  | 'missing-code'
  | 'duplicate-code'
  | 'unmatched'
  | 'needs-review';

export interface PropertyCodeExtractionRow {
  propertyId: string;
  fileNameCode: string;
  complianceCode: string | null;
  resolvedCode: string;
  propertyName: string;
  matrixFile: string;
  complianceFile: string;
  matrixMatch: boolean;
  mappingStatus: PropertyMappingStatus;
}

export interface WorkbookPropertyIdentity {
  /** Lowercase key used to pair matrix + compliance uploads. */
  matchKey: string;
  /** Voyager / export property code (e.g. b09). */
  voyagerCode: string;
  /** Human-readable property name when available. */
  displayName: string;
}

function isShortPropertyCode(value: string): boolean {
  const v = cleanTrim(value);
  return v.length > 0 && v.length <= 12 && /^[A-Za-z0-9_-]+$/.test(v);
}

function firstFileName(upload: UploadedFileMeta | UploadedFileMeta[] | undefined): string {
  if (!upload) {
    return '';
  }
  if (Array.isArray(upload)) {
    const valid = upload.filter((u) => u.valid);
    return valid[0]?.file.name ?? upload[0]?.file.name ?? '';
  }
  return upload.file.name;
}

@Injectable({ providedIn: 'root' })
export class PropertyCodeExtractionService {
  /** Read property code from compliance workbook Property Control B3 (same field as Excel validation tool). */
  /** Property Control B3 on matrix or compliance workbooks (Excel validation tool field). */
  async readPropertyControlCode(file: File): Promise<string | null> {
    return this.readCodeFromComplianceWorkbook(file);
  }

  async resolvePropertyCodeForWorkbook(file: File, role: 'matrix' | 'compliance' = 'compliance'): Promise<string> {
    const identity = await this.resolveWorkbookIdentity(file, role);
    return identity.voyagerCode;
  }

  async resolveWorkbookIdentity(
    file: File,
    role: 'matrix' | 'compliance',
  ): Promise<WorkbookPropertyIdentity> {
    const fileNameCode = extractPropertyCodeFromFileName(file.name);
    const voyagerHint = /^[A-Za-z]\d{2,5}$/i.test(fileNameCode) ? fileNameCode : '';

    try {
      const buffer = await file.arrayBuffer();
      const wb = XLSX.read(buffer, { type: 'array', cellDates: true });

      const b3 = this.readPropertyControlB3FromWorkbook(wb);
      const matrixColumn = role === 'matrix' ? this.readMatrixPropertyCodeFromWorkbook(wb) : null;
      const matrixName = role === 'matrix' ? this.readMatrixPropertyNameFromWorkbook(wb) : null;
      const unitTypeCodes =
        role === 'compliance' ? this.readUnitTypeCodesFromWorkbook(wb) : [];

      const wsPc = this.getPropertyControlSheet(wb);
      const wsAdapter = wsPc ? adapterFromXlsxSheet(wsPc.sheet, wsPc.name) : undefined;

      let voyagerCode = cleanTrim(voyagerHint || matrixColumn || '');
      if (!voyagerCode) {
        voyagerCode = resolveSourcePropertyCode(wsAdapter, voyagerHint, unitTypeCodes);
      }
      if (!voyagerCode && b3 && isShortPropertyCode(b3)) {
        voyagerCode = cleanTrim(b3);
      }
      if (!voyagerCode) {
        voyagerCode = fileNameCode;
      }

      let displayName = cleanTrim(b3 ?? '');
      if (!displayName || isShortPropertyCode(displayName)) {
        displayName = cleanTrim(matrixName ?? '') || voyagerCode;
      }

      const matchKey = voyagerCode.toLowerCase();
      return { matchKey, voyagerCode, displayName };
    } catch {
      return {
        matchKey: fileNameCode.toLowerCase(),
        voyagerCode: fileNameCode,
        displayName: fileNameCode,
      };
    }
  }

  async readCodeFromComplianceWorkbook(file: File): Promise<string | null> {
    try {
      const buffer = await file.arrayBuffer();
      const wb = XLSX.read(buffer, { type: 'array', cellDates: true });
      return this.readPropertyControlB3FromWorkbook(wb);
    } catch {
      return null;
    }
  }

  private readPropertyControlB3FromWorkbook(wb: XLSX.WorkBook): string | null {
    const wsPc = this.getPropertyControlSheet(wb);
    if (!wsPc) {
      return null;
    }
    const cell = wsPc.sheet['B3'];
    const raw = cell?.v ?? cell?.w;
    const code = cleanTrim(String(raw ?? ''));
    if (code === '' || code === '0') {
      return null;
    }
    return code;
  }

  private getPropertyControlSheet(wb: XLSX.WorkBook): { name: string; sheet: XLSX.WorkSheet } | null {
    const sheetName =
      wb.SheetNames.find((n) => cleanTrim(n).toLowerCase() === 'property control') ?? wb.SheetNames[0];
    if (!sheetName) {
      return null;
    }
    return { name: sheetName, sheet: wb.Sheets[sheetName]! };
  }

  private readMatrixPropertyCodeFromWorkbook(wb: XLSX.WorkBook): string | null {
    for (const name of wb.SheetNames) {
      const sheet = wb.Sheets[name];
      if (!sheet) {
        continue;
      }
      const ws = adapterFromXlsxSheet(sheet, name);
      const code = this.readPropertyCodeColumnFirstRow(ws, 5);
      if (code) {
        return code;
      }
      const codeRow6 = this.readPropertyCodeColumnFirstRow(ws, 6);
      if (codeRow6) {
        return codeRow6;
      }
    }
    return null;
  }

  private readMatrixPropertyNameFromWorkbook(wb: XLSX.WorkBook): string | null {
    for (const name of wb.SheetNames) {
      const sheet = wb.Sheets[name];
      if (!sheet) {
        continue;
      }
      const ws = adapterFromXlsxSheet(sheet, name);
      const headerRow = 5;
      let colName = 0;
      const lastCol = ws.lastColInRow(headerRow);
      for (let c = 1; c <= lastCol; c++) {
        const h = cleanTrim(ws.get(headerRow, c) ?? '').toLowerCase();
        if (h.includes('property name') || h === 'name') {
          colName = c;
          break;
        }
      }
      if (colName > 0) {
        const val = cleanTrim(ws.get(headerRow + 1, colName) ?? '');
        if (val) {
          return val;
        }
      }
    }
    return null;
  }

  private readPropertyCodeColumnFirstRow(ws: WorksheetAdapter, headerRow: number): string | null {
    let colCode = 0;
    const lastCol = ws.lastColInRow(headerRow);
    for (let c = 1; c <= lastCol; c++) {
      const h = cleanTrim(ws.get(headerRow, c) ?? '').toLowerCase();
      if (h.includes('property code') || h === 'code' || h.includes('voyager code')) {
        colCode = c;
        break;
      }
    }
    if (colCode <= 0) {
      return null;
    }
    for (let r = headerRow + 1; r <= headerRow + 15; r++) {
      const val = cleanTrim(ws.get(r, colCode) ?? '');
      if (val && val !== '0') {
        return val;
      }
    }
    return null;
  }

  private readUnitTypeCodesFromWorkbook(wb: XLSX.WorkBook): string[] {
    const sheetName = wb.SheetNames.find((n) =>
      cleanTrim(n).toLowerCase().includes('ami'),
    );
    if (!sheetName) {
      return [];
    }
    const sheet = wb.Sheets[sheetName];
    if (!sheet) {
      return [];
    }
    const ws = adapterFromXlsxSheet(sheet, sheetName);
    const headerRow = 1;
    let colUnit = 0;
    const lastCol = ws.lastColInRow(headerRow);
    for (let c = 1; c <= lastCol; c++) {
      const h = cleanTrim(ws.get(headerRow, c) ?? '').toLowerCase();
      if (h.includes('voyager unit type') && !h.includes('description')) {
        colUnit = c;
        break;
      }
    }
    if (colUnit <= 0) {
      return [];
    }
    const codes: string[] = [];
    for (let r = headerRow + 1; r <= headerRow + 200; r++) {
      const val = cleanTrim(ws.get(r, colUnit) ?? '');
      if (val) {
        codes.push(val);
      }
    }
    return codes;
  }

  async extractForProperties(properties: ValidationProperty[]): Promise<PropertyCodeExtractionRow[]> {
    const matrixKey = propertyMatrixSlotKey();
    const complianceKey = buildingComplianceSlotKey();
    const rows: PropertyCodeExtractionRow[] = [];

    for (const prop of properties) {
      const matrixUpload = prop.uploads[matrixKey];
      const complianceUpload = prop.uploads[complianceKey];
      const matrixFile = firstFileName(matrixUpload);
      const complianceFile = firstFileName(complianceUpload);

      const complianceFileObj = this.firstValidFile(complianceUpload);
      const matrixFileObj = this.firstValidFile(matrixUpload);

      let complianceCode: string | null = null;
      if (complianceFileObj) {
        complianceCode = await this.readPropertyControlCode(complianceFileObj);
      }

      let matrixCode: string | null = null;
      if (matrixFileObj) {
        matrixCode = await this.readPropertyControlCode(matrixFileObj);
      }

      const fileNameCode = extractPropertyCodeFromFileName(
        matrixFile || complianceFile || prop.code || prop.name,
      );

      const resolvedCode = complianceCode ?? matrixCode ?? prop.code ?? fileNameCode;
      const matrixMatch =
        resolvedCode.toLowerCase() === fileNameCode.toLowerCase() ||
        (prop.code ?? '').toLowerCase() === resolvedCode.toLowerCase();

      rows.push({
        propertyId: prop.id,
        fileNameCode,
        complianceCode,
        resolvedCode,
        propertyName: prop.name,
        matrixFile,
        complianceFile,
        matrixMatch,
        mappingStatus: 'needs-review',
      });
    }

    this.refreshMappingStatuses(rows, properties);
    return rows;
  }

  refreshMappingStatuses(rows: PropertyCodeExtractionRow[], properties: ValidationProperty[]): void {
    this.applyMappingStatuses(rows, properties);
  }

  private firstValidFile(upload: UploadedFileMeta | UploadedFileMeta[] | undefined): File | null {
    if (!upload) {
      return null;
    }
    if (Array.isArray(upload)) {
      const meta = upload.find((u) => u.valid) ?? upload[0];
      return meta?.file ?? null;
    }
    return upload.valid ? upload.file : null;
  }

  private applyMappingStatuses(rows: PropertyCodeExtractionRow[], properties: ValidationProperty[]): void {
    const codeCounts = new Map<string, number>();
    for (const row of rows) {
      const k = row.resolvedCode.toLowerCase();
      codeCounts.set(k, (codeCounts.get(k) ?? 0) + 1);
    }

    for (const row of rows) {
      if (row.resolvedCode === '') {
        row.mappingStatus = 'missing-code';
        continue;
      }
      if ((codeCounts.get(row.resolvedCode.toLowerCase()) ?? 0) > 1) {
        row.mappingStatus = 'duplicate-code';
        continue;
      }
      const prop = properties.find((p) => p.id === row.propertyId);
      if (!prop) {
        row.mappingStatus = 'unmatched';
        continue;
      }
      const propCode = (prop.code ?? prop.name).toLowerCase();
      if (propCode === row.resolvedCode.toLowerCase() || row.matrixMatch) {
        row.mappingStatus = 'matched';
      } else {
        row.mappingStatus = 'unmatched';
      }
    }
  }
}

function adapterFromXlsxSheet(sheet: XLSX.WorkSheet, name: string): WorksheetAdapter {
  const rows = XLSX.utils.sheet_to_json<CellValue[]>(sheet, { header: 1, defval: null });
  return WorksheetAdapter.fromMatrix(name, rows);
}
