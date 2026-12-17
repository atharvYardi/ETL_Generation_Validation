import type { Style } from 'exceljs';
import { vbaVal } from './excel-common';
import {
  adapterFromExcelSheet,
  applyStyleSnapshot,
  cellText,
  cloneCellStyle,
  detachMerges,
  fillExportStats,
  insertColumnsAfter,
  loadClientWorkbook,
  reattachMerges,
  snapshotStyle,
  writeWorkbookBuffer,
  type ClientExportStats,
} from './client-validation-report-export.common';
import {
  extractSecurityDepositClientReportRows,
  matchSecDepClientRowToValidation,
} from './client-validation-report.data';
import {
  findHeaderColumnMulti,
  isDataRow,
  isDepositHeader,
} from '../services/macros/sec-dep-filter.macro';
import type { WorksheetAdapter } from './worksheet-adapter';
import type { ClientValidationReportRow } from '../models/client-validation-report.models';

const VOY_HEADERS = {
  unit: 'Voyager Unit',
  person: 'Voyager Person Name',
  tenantCode: 'Voyager Tenant Code',
  balance: 'Voyager Balance On Hand',
} as const;

function findBostonPostDepositColumns(wsAdapter: WorksheetAdapter): {
  headerRow: number;
  colUnit: number;
  colName: number;
  colBal: number;
  dataStartRow: number;
  lastRow: number;
} | null {
  const lastRow = wsAdapter.findLastUsedRow();
  for (let r = 1; r <= lastRow - 1; r++) {
    if (!isDepositHeader(wsAdapter, r)) {
      continue;
    }
    const colUnit = findHeaderColumnMulti(wsAdapter, r, 'apt', '');
    const colName = findHeaderColumnMulti(wsAdapter, r, 'person name', '');
    const colBal = findHeaderColumnMulti(wsAdapter, r, 'balance', 'date');
    if (colUnit > 0 && colName > 0 && colBal > 0) {
      return {
        headerRow: r,
        colUnit,
        colName,
        colBal,
        dataStartRow: r + 2,
        lastRow,
      };
    }
  }
  return null;
}

/**
 * Export Deposits On Hand client file with Voyager comparison columns inserted (additive export).
 */
export async function exportSecurityDepositClientValidationReport(
  sourceBuffer: ArrayBuffer,
  validationSheet: WorksheetAdapter,
  /** Rows already computed for the grid — reused so export doesn't recalculate validation. */
  precomputedRows?: ClientValidationReportRow[],
  stats?: ClientExportStats,
): Promise<ArrayBuffer> {
  const validationRows = precomputedRows ?? extractSecurityDepositClientReportRows(validationSheet);
  const placed = new Set<number>();
  const wb = loadClientWorkbook(sourceBuffer);

  const srcWs = wb.worksheets[0];
  if (!srcWs) {
    throw new Error('Client report has no worksheets.');
  }

  const clientAdapter = adapterFromExcelSheet(srcWs);
  const layout = findBostonPostDepositColumns(clientAdapter);
  if (!layout) {
    throw new Error('Could not locate Deposits On Hand headers in the client report.');
  }

  const { headerRow, colUnit, colName, colBal, dataStartRow, lastRow } = layout;
  // Snapshot header styles now: splicing columns shifts cell contents, cell objects stay put.
  const styleUnit = snapshotStyle(srcWs.getCell(headerRow, colUnit));
  const styleName = snapshotStyle(srcWs.getCell(headerRow, colName));
  const styleBal = snapshotStyle(srcWs.getCell(headerRow, colBal));
  const subHeaderRow = headerRow + 1;

  let u = colUnit;
  let n = colName;
  let b = colBal;

  const merges = detachMerges(srcWs);
  const originalWidths = new Map<number, number | undefined>();
  for (const c of [colUnit, colName, colBal]) {
    originalWidths.set(c, srcWs.getColumn(c).width);
  }

  insertColumnsAfter(srcWs, b, 1);
  const colVoyBal = b + 1;

  insertColumnsAfter(srcWs, n, 2);
  const colVoyPerson = n + 1;
  const colVoyTcode = n + 2;
  b += 2;
  const colVoyBalFinal = colVoyBal + 2;

  insertColumnsAfter(srcWs, u, 1);
  const colVoyUnit = u + 1;
  n += 1;
  b += 1;
  const colVoyPersonFinal = colVoyPerson + 1;
  const colVoyTcodeFinal = colVoyTcode + 1;
  const colBalFinal = b;
  const colVoyBalIdx = colVoyBalFinal + 1;

  reattachMerges(srcWs, merges, [
    { afterCol: colBal, count: 1 },
    { afterCol: colName, count: 2 },
    { afterCol: colUnit, count: 1 },
  ]);

  const putHeader = (row: number, col: number, text: string, style: Partial<Style>): void => {
    const cell = srcWs.getCell(row, col);
    cell.value = text;
    applyStyleSnapshot(cell, style);
  };
  putHeader(headerRow, colVoyUnit, VOY_HEADERS.unit, styleUnit);
  putHeader(headerRow, colVoyPersonFinal, VOY_HEADERS.person, styleName);
  putHeader(headerRow, colVoyTcodeFinal, VOY_HEADERS.tenantCode, styleName);
  putHeader(headerRow, colVoyBalIdx, VOY_HEADERS.balance, styleBal);
  if (subHeaderRow <= lastRow) {
    putHeader(subHeaderRow, colVoyUnit, '', styleUnit);
    putHeader(subHeaderRow, colVoyPersonFinal, '', styleName);
    putHeader(subHeaderRow, colVoyTcodeFinal, '', styleName);
    putHeader(subHeaderRow, colVoyBalIdx, '', styleBal);
  }
  const widthUnit = originalWidths.get(colUnit);
  const widthName = originalWidths.get(colName);
  const widthBal = originalWidths.get(colBal);
  if (widthUnit) {
    srcWs.getColumn(colVoyUnit).width = widthUnit;
  }
  if (widthName) {
    srcWs.getColumn(colVoyPersonFinal).width = widthName;
    srcWs.getColumn(colVoyTcodeFinal).width = Math.max(14, widthName / 2);
  }
  if (widthBal) {
    srcWs.getColumn(colVoyBalIdx).width = Math.max(widthBal, 16);
  }

  const colUnitFinal = u;
  const colNameFinal = n;

  for (let r = dataStartRow; r <= lastRow; r++) {
    const unitCell = srcWs.getCell(r, colUnitFinal);
    const nameCell = srcWs.getCell(r, colNameFinal);
    const unitText = cellText(unitCell);
    const personText = cellText(nameCell);
    if (!isDataRow(clientAdapter, r, colUnitFinal) && unitText === '') {
      continue;
    }

    const hit = matchSecDepClientRowToValidation(unitText, personText, validationRows);
    if (hit) {
      placed.add(hit.sourceSheetRow);
    }

    const voyUnit = hit?.voyagerUnit ?? '';
    const voyPerson = hit?.voyagerPersonName ?? '';
    const voyCode = hit?.voyagerTenantCode ?? '';
    const voyBal = hit?.voyagerBalanceOnHand ?? '';

    const vu = srcWs.getCell(r, colVoyUnit);
    vu.value = voyUnit;
    cloneCellStyle(unitCell, vu);

    const vp = srcWs.getCell(r, colVoyPersonFinal);
    vp.value = voyPerson;
    cloneCellStyle(nameCell, vp);

    const vt = srcWs.getCell(r, colVoyTcodeFinal);
    vt.value = voyCode;
    cloneCellStyle(nameCell, vt);

    const vb = srcWs.getCell(r, colVoyBalIdx);
    if (voyBal !== '') {
      vb.value = vbaVal(voyBal);
    }
    const balCell = srcWs.getCell(r, colBalFinal);
    cloneCellStyle(balCell, vb);
    if (balCell.numFmt) {
      vb.numFmt = balCell.numFmt;
    }
  }

  fillExportStats(stats, validationRows, placed);
  return writeWorkbookBuffer(wb);
}
