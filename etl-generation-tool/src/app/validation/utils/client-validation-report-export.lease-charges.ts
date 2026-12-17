import type { Cell, Worksheet } from 'exceljs';
import { cleanTrim, findHeaderColumn, findHeaderRowDynamic, vbaVal } from './excel-common';
import {
  adapterFromExcelSheet,
  cellText,
  cloneCellStyle,
  detachMerges,
  fillExportStats,
  insertColumnsAfter,
  loadClientWorkbook,
  reattachMerges,
  writeWorkbookBuffer,
  type ClientExportStats,
} from './client-validation-report-export.common';
import type { ClientValidationReportRow } from '../models/client-validation-report.models';
import {
  LEASE_MSG_NOT_FOUND,
  buildLeaseRowIndex,
  extractLeaseChargesClientReportRows,
} from './client-validation-report.lease-charges.data';
import type { WorksheetAdapter } from './worksheet-adapter';

const HEADERS = {
  unit: 'Voyager Unit',
  person: 'Voyager Resident Name',
  rent: 'Voyager Rent',
  subsidy: 'Voyager Subsidy Amount',
  status: 'Validation Status',
  comments: 'Comments',
} as const;

const STATUS_FILL: Record<string, string> = {
  Pass: 'FFC6EFCE',
  Partial: 'FFFFEB9C',
  Fail: 'FFFFC7CE',
};

function findRentRollLayout(wsAdapter: WorksheetAdapter): {
  headerRow: number;
  colUnit: number;
  colName: number;
  colRent: number;
  colSubsidy: number;
  dataStartRow: number;
  lastRow: number;
} | null {
  const headerRow = findHeaderRowDynamic(wsAdapter, ['Apt Nbr', 'Tenant Name']);
  const colUnit = findHeaderColumn(wsAdapter, 'Apt Nbr');
  const colName = findHeaderColumn(wsAdapter, 'Tenant Name');
  const colRent = findHeaderColumn(wsAdapter, 'Rent');
  const colSubsidy = findHeaderColumn(wsAdapter, 'Subsidy');
  if (headerRow === 0 || colUnit === 0 || colName === 0 || colRent === 0 || colSubsidy === 0) {
    return null;
  }
  return {
    headerRow,
    colUnit,
    colName,
    colRent,
    colSubsidy,
    dataStartRow: headerRow + 1,
    lastRow: wsAdapter.findLastUsedRow(),
  };
}

function lastHeaderColumn(ws: Worksheet, headerRow: number): number {
  let last = 0;
  ws.getRow(headerRow).eachCell({ includeEmpty: false }, (cell, colNumber) => {
    if (cellText(cell) !== '') {
      last = Math.max(last, colNumber);
    }
  });
  return last;
}

function styleStatusCell(cell: Cell, status: string): void {
  const argb = STATUS_FILL[status];
  if (argb) {
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb } };
  }
  cell.alignment = { ...(cell.alignment ?? {}), horizontal: 'center', vertical: 'middle' };
  cell.font = { ...(cell.font ?? {}), bold: true };
}

/**
 * Lease Charges client report: the uploaded Rent Roll exactly as received, plus Voyager comparison
 * columns — Voyager Unit (after Apt Nbr), Voyager Resident Name (after Tenant Name), Voyager Rent
 * (after Rent), Voyager Subsidy Amount (after Subsidy) — and Validation Status / Comments at the end.
 */
export async function exportLeaseChargesClientValidationReport(
  sourceBuffer: ArrayBuffer,
  validationSheet: WorksheetAdapter,
  /** Rows already computed for the grid — reused so export doesn't recalculate validation. */
  precomputedRows?: ClientValidationReportRow[],
  stats?: ClientExportStats,
): Promise<ArrayBuffer> {
  const validationRows = precomputedRows ?? extractLeaseChargesClientReportRows(validationSheet);
  const placed = new Set<number>();
  const findRow = buildLeaseRowIndex(validationRows);

  const wb = loadClientWorkbook(sourceBuffer);
  const srcWs = wb.worksheets[0];
  if (!srcWs) {
    throw new Error('Client report has no worksheets.');
  }

  const layout = findRentRollLayout(adapterFromExcelSheet(srcWs));
  if (!layout) {
    throw new Error('Could not locate Rent Roll headers (Apt Nbr, Tenant Name, Rent, Subsidy) in the client report.');
  }

  const { headerRow, colUnit, colName, colRent, colSubsidy, dataStartRow, lastRow } = layout;
  if (!(colUnit < colName && colName < colRent && colRent < colSubsidy)) {
    throw new Error('Unexpected Rent Roll column order (expected Apt Nbr, Tenant Name, Rent, Subsidy).');
  }

  // Snapshot header styles now: column insertion moves cells, so cell objects can't be reused afterwards.
  const snap = (col: number): Partial<Cell['style']> =>
    JSON.parse(JSON.stringify(srcWs.getCell(headerRow, col).style ?? {}));
  const styleUnit = snap(colUnit);
  const styleName = snap(colName);
  const styleRent = snap(colRent);
  const styleSubsidy = snap(colSubsidy);
  const styleLast = snap(lastHeaderColumn(srcWs, headerRow) || colSubsidy);
  const widthName = srcWs.getColumn(colName).width;
  const widthRent = srcWs.getColumn(colRent).width;
  const widthSubsidy = srcWs.getColumn(colSubsidy).width;
  const widthUnit = srcWs.getColumn(colUnit).width;

  // Merged titles are detached while columns move (ExcelJS corrupts merged cells on splice), then restored.
  const merges = detachMerges(srcWs);
  // Insert right-to-left so the original column indexes stay valid while inserting.
  insertColumnsAfter(srcWs, colSubsidy, 1);
  insertColumnsAfter(srcWs, colRent, 1);
  insertColumnsAfter(srcWs, colName, 1);
  insertColumnsAfter(srcWs, colUnit, 1);
  reattachMerges(srcWs, merges, [
    { afterCol: colSubsidy, count: 1 },
    { afterCol: colRent, count: 1 },
    { afterCol: colName, count: 1 },
    { afterCol: colUnit, count: 1 },
  ]);

  const cUnit = colUnit;
  const cVoyUnit = colUnit + 1;
  const cName = colName + 1;
  const cVoyName = colName + 2;
  const cRent = colRent + 2;
  const cVoyRent = colRent + 3;
  const cSubsidy = colSubsidy + 3;
  const cVoySubsidy = colSubsidy + 4;

  const putHeader = (col: number, text: string, style: Partial<Cell['style']>): void => {
    const cell = srcWs.getCell(headerRow, col);
    cell.value = text;
    cell.style = JSON.parse(JSON.stringify(style));
  };
  putHeader(cVoyUnit, HEADERS.unit, styleUnit);
  putHeader(cVoyName, HEADERS.person, styleName);
  putHeader(cVoyRent, HEADERS.rent, styleRent);
  putHeader(cVoySubsidy, HEADERS.subsidy, styleSubsidy);

  const lastCol = Math.max(lastHeaderColumn(srcWs, headerRow), cVoySubsidy);
  const cStatus = lastCol + 1;
  const cComments = lastCol + 2;
  putHeader(cStatus, HEADERS.status, styleLast);
  putHeader(cComments, HEADERS.comments, styleLast);

  if (widthUnit) {
    srcWs.getColumn(cVoyUnit).width = widthUnit;
  }
  srcWs.getColumn(cVoyName).width = widthName ?? 28;
  srcWs.getColumn(cVoyRent).width = widthRent ?? 10;
  srcWs.getColumn(cVoySubsidy).width = Math.max(widthSubsidy ?? 10, 12);
  srcWs.getColumn(cStatus).width = 16;
  srcWs.getColumn(cComments).width = 70;

  for (let r = dataStartRow; r <= lastRow; r++) {
    const unitCell = srcWs.getCell(r, cUnit);
    const nameCell = srcWs.getCell(r, cName);
    const unitText = cellText(unitCell);
    const nameText = cellText(nameCell);
    if (unitText === '') {
      continue; // title / total / blank rows keep the client's original content untouched
    }

    const hit = findRow(unitText, nameText);
    if (hit) {
      placed.add(hit.sourceSheetRow);
    }

    const vu = srcWs.getCell(r, cVoyUnit);
    vu.value = hit?.voyagerUnit ?? '';
    cloneCellStyle(unitCell, vu);

    const vn = srcWs.getCell(r, cVoyName);
    vn.value = hit?.voyagerPersonName ?? '';
    cloneCellStyle(nameCell, vn);

    const vr = srcWs.getCell(r, cVoyRent);
    cloneCellStyle(srcWs.getCell(r, cRent), vr);
    if (hit && hit.voyagerRent !== undefined && hit.voyagerRent !== '') {
      vr.value = vbaVal(hit.voyagerRent);
    }

    const vs = srcWs.getCell(r, cVoySubsidy);
    cloneCellStyle(srcWs.getCell(r, cSubsidy), vs);
    if (hit && hit.voyagerSubsidyAmount !== undefined && hit.voyagerSubsidyAmount !== '') {
      vs.value = vbaVal(hit.voyagerSubsidyAmount);
    }

    const status = hit?.validationStatus ?? 'Fail';
    const sc = srcWs.getCell(r, cStatus);
    cloneCellStyle(nameCell, sc);
    sc.value = status;
    styleStatusCell(sc, status);

    const cc = srcWs.getCell(r, cComments);
    cloneCellStyle(nameCell, cc);
    cc.value = cleanTrim(hit?.comments ?? LEASE_MSG_NOT_FOUND);
    cc.alignment = { ...(cc.alignment ?? {}), wrapText: true, vertical: 'top' };
  }

  fillExportStats(stats, validationRows, placed);
  return writeWorkbookBuffer(wb);
}
