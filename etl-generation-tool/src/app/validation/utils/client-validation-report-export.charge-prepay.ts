import * as ExcelJSNs from 'exceljs';
import type { Cell, Fill, Style, Workbook } from 'exceljs';
import { cleanTrim } from './excel-common';
import {
  applyStyleSnapshot,
  assertValidXlsxBuffer,
  cellText,
  detachMerges,
  fillExportStats,
  insertColumnsAfter,
  loadClientWorkbook,
  reattachMerges,
  snapshotStyle,
  writeWorkbookBuffer,
  type ClientExportStats,
  type MergeRange,
} from './client-validation-report-export.common';
import { applyAgingReportLook, applyReportPrintLayout } from './client-report-look';
import { createVoyagerLineLookup, normalizeChargePrepayUnitKey } from './charge-prepay.compare';
import {
  amountColumnsBothBlankOrZero,
  CP_COL_VOY_CURRENT,
  findLastDataRow,
  findSheetWithHeaders,
  isConfiguredHeaderRow,
  normalizeHeaderText,
  parseAmountPreserveSign,
} from './charge-prepay.helpers';
import { extractChargePrepayClientReportRows } from './client-validation-report.data';
import type { WorksheetAdapter } from './worksheet-adapter';
import type { ClientValidationReportRow } from '../models/client-validation-report.models';
import { WorkbookRuntime } from '../services/workbook-runtime';

const ExcelJS: typeof ExcelJSNs = ((ExcelJSNs as unknown as { default?: typeof ExcelJSNs }).default ??
  ExcelJSNs) as typeof ExcelJSNs;

const CP_NEW_HEADERS = {
  voyagerTenant: 'Voyager Tenant Name',
  tenantValidation: 'Tenant Validation',
  voyagerCharge: 'Voyager Charge Code',
  chargeValidation: 'Charge Code Validation',
  voyagerCurrent: 'Voyager Current Amount',
  amountValidation: 'Amount Validation',
  remarks: 'Remarks',
} as const;

const SHEET_COL_VOY_NAME = 14;
const SHEET_COL_VOY_CHARGE = 16;
/** Same number format the Voyager A/R Aging report uses: 1,234.00 and (34.00) for negatives. */
const AMOUNT_FORMAT = '#,##0.00_);(#,##0.00)';
const PASS_FILL: Fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFC6EFCE' } };
const FAIL_FILL: Fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFC7CE' } };

interface VoyagerDisplay {
  tenant: string;
  charge: string;
  current: number | null;
}

/** Writes a value unless the cell is a covered (non-master) cell of a merged range — that would overwrite the master. */
function putValue(cell: Cell, value: string | number): void {
  if (cell.isMerged && cell.master && cell.master.address !== cell.address) {
    return;
  }
  cell.value = value;
}

/** Loads the client file; real .xlsx files keep every style, .xls files are converted (styles are lost). */
function loadClientWorkbookKeepingStyles(buffer: ArrayBuffer): Promise<{ wb: Workbook; converted: boolean }> {
  const sig = new Uint8Array(buffer, 0, Math.min(2, buffer.byteLength));
  if (sig.length === 2 && sig[0] === 0x50 && sig[1] === 0x4b) {
    const wb = new ExcelJS.Workbook();
    return wb.xlsx.load(buffer).then(
      () => ({ wb, converted: false }),
      () => ({ wb: loadClientWorkbook(buffer), converted: true }),
    );
  }
  return Promise.resolve({ wb: loadClientWorkbook(buffer), converted: true });
}

/** Right edge of the merged cell(s) that start in `col` within the table (a header like "Name" spans C:G). */
function rightEdgeOf(col: number, merges: MergeRange[], top: number, bottom: number): number {
  let edge = col;
  for (const m of merges) {
    if (m.left === col && m.top >= top && m.top <= bottom) {
      edge = Math.max(edge, m.right);
    }
  }
  return edge;
}

/**
 * Charge & Prepay client report (A/R Aging): the client's own file with Voyager columns inserted
 * next to the matching client columns. Client rows are mapped to validation rows exactly like the
 * validation import does (same header detection and row skipping), so nothing is re-matched here:
 *
 *   Apt Nbr | Voyager Tenant Name | Name | Tenant Validation | Receivable Type | Voyager Charge Code |
 *   Charge Code Validation | Balance (source amount) | Voyager Current Amount | Amount Validation | Remarks
 *
 * New columns are inserted after the *right edge* of the client's merged cells (Name is C:G, Receivable
 * Type S:V …) so merged headers and rows are never split.
 */
export async function exportChargePrepayClientValidationReport(
  sourceBuffer: ArrayBuffer,
  validationSheet: WorksheetAdapter,
  configSheet: WorksheetAdapter | null,
  /** Rows already computed for the grid — reused so export doesn't recalculate validation. */
  precomputedRows?: ClientValidationReportRow[],
  stats?: ClientExportStats,
): Promise<ArrayBuffer> {
  if (!configSheet) {
    throw new Error("The 'Config' sheet is required to read the configured A/R Aging headers.");
  }
  const reportRows = precomputedRows ?? extractChargePrepayClientReportRows(validationSheet, configSheet);
  const rowByValidationRow = new Map(reportRows.map((r) => [r.sourceSheetRow, r]));
  const placed = new Set<number>();

  // ---- Locate the A/R Aging table exactly as the import does -------------------------------
  const hdrs = [38, 39, 40, 41, 42].map((r) => normalizeHeaderText(String(configSheet.get(r, 2) ?? '')));
  const external = WorkbookRuntime.loadExternalFromXlsxBuffer('client-report.xlsx', sourceBuffer);
  const found = findSheetWithHeaders(external.worksheets(), hdrs);
  if (!found) {
    throw new Error('Could not find all configured A/R Aging column headers in the client report.');
  }
  const { ws: clientAdapter, hdrRow, colMap } = found;
  const originRow = clientAdapter.meta.origin?.r0 ?? 0;
  const originCol = clientAdapter.meta.origin?.c0 ?? 0;
  const lastDataRow = findLastDataRow(clientAdapter, hdrRow, colMap[0]);
  if (lastDataRow <= hdrRow || colMap.slice(0, 4).some((c) => c <= 0)) {
    throw new Error('Could not locate the A/R Aging data rows in the client report.');
  }

  const colUnit = colMap[0] + originCol;
  const colName = colMap[1] + originCol;
  const colCharge = colMap[2] + originCol;
  const colAmount = colMap[3] + originCol;

  const { wb, converted } = await loadClientWorkbookKeepingStyles(sourceBuffer);
  const srcWs = wb.getWorksheet(clientAdapter.name) ?? wb.worksheets[0];
  if (!srcWs) {
    throw new Error('Client report has no worksheets.');
  }

  const lastRowAbs = Math.max(lastDataRow + originRow, srcWs.rowCount);
  const cols4 = [colUnit, colName, colCharge, colAmount];

  // Merged cells decide where a column really ends (and how tall the header is).
  const merges = detachMerges(srcWs);

  // The import accepts the header a few lines early (a title row above it may be part of the 3-line
  // header window); the real column headers are the first row where Apt and Name both have text.
  const firstGuess = hdrRow + originRow;
  let headerTop = firstGuess;
  for (let r = firstGuess; r <= Math.min(firstGuess + 3, lastRowAbs); r++) {
    if (cellText(srcWs.getCell(r, colUnit)) !== '' && cellText(srcWs.getCell(r, colName)) !== '') {
      headerTop = r;
      break;
    }
  }

  // Only the header band decides how wide a column is. Data rows contain wide merges (section titles,
  // "Apt: n Total:" labels …) that start in the same column and must not move the edges.
  const headerScanBottom = Math.min(headerTop + 2, lastRowAbs);
  if (!(colUnit < colName && colName < colCharge && colCharge < colAmount)) {
    reattachMerges(srcWs, merges, []);
    console.error('[ClientValidationReport] A/R Aging columns found at', { colUnit, colName, colCharge, colAmount });
    throw new Error(
      `Unexpected A/R Aging column order (expected Apt, Name, Receivable Type, Amount; found columns ${colUnit}, ${colName}, ${colCharge}, ${colAmount}).`,
    );
  }
  // An edge never reaches into the next client column, even if the merges are irregular.
  const edgeUnit = Math.min(rightEdgeOf(colUnit, merges, headerTop, headerScanBottom), colName - 1);
  const edgeName = Math.min(rightEdgeOf(colName, merges, headerTop, headerScanBottom), colCharge - 1);
  const edgeCharge = Math.min(rightEdgeOf(colCharge, merges, headerTop, headerScanBottom), colAmount - 1);
  const edgeAmount = rightEdgeOf(colAmount, merges, headerTop, headerScanBottom);

  let headerBottom = headerTop;
  for (const m of merges) {
    if (m.top === headerTop && cols4.includes(m.left)) {
      headerBottom = Math.max(headerBottom, m.bottom);
    }
  }
  const headerIsMerged = headerBottom > headerTop;
  const origLastCol = Math.max(srcWs.columnCount, edgeAmount);

  // Widths of an .xls come from the SheetJS reading of the file (the converter drops them).
  if (converted) {
    (clientAdapter.meta.colWidths ?? []).forEach((w, idx) => {
      const col = idx + 1 + originCol;
      if (w && !srcWs.getColumn(col).width) {
        srcWs.getColumn(col).width = w;
      }
    });
  }

  // Header label row: top of the merged header; without merges the lowest non-empty header cell.
  let labelRow = headerTop;
  if (!headerIsMerged) {
    for (const c of cols4) {
      for (let r = headerTop; r <= Math.min(headerTop + 2, lastRowAbs); r++) {
        if (cellText(srcWs.getCell(r, c)) !== '') {
          labelRow = Math.max(labelRow, r);
        }
      }
    }
  }

  if (converted) {
    applyAgingReportLook(srcWs, {
      headerTop,
      headerBottom: Math.max(headerBottom, labelRow),
      lastRow: lastRowAbs,
      lastCol: origLastCol,
      unitCol: colUnit,
      nameCol: colName,
    });
  }

  // ---- Snapshots taken before splicing (cell objects stay put, contents/styles move) -------
  const bandStyles = new Map<string, Partial<Style>>();
  const widths = new Map<number, number | undefined>();
  for (const c of cols4) {
    widths.set(c, srcWs.getColumn(c).width);
    for (let r = headerTop; r <= lastRowAbs; r++) {
      bandStyles.set(`${r}:${c}`, snapshotStyle(srcWs.getCell(r, c)));
    }
  }

  insertColumnsAfter(srcWs, edgeAmount, 2);
  insertColumnsAfter(srcWs, edgeCharge, 2);
  insertColumnsAfter(srcWs, edgeName, 1);
  insertColumnsAfter(srcWs, edgeUnit, 1);
  reattachMerges(srcWs, merges, [
    { afterCol: edgeAmount, count: 2 },
    { afterCol: edgeCharge, count: 2 },
    { afterCol: edgeName, count: 1 },
    { afterCol: edgeUnit, count: 1 },
  ]);

  const out = {
    voyTenant: edgeUnit + 1,
    tenantVal: edgeName + 2,
    voyCharge: edgeCharge + 3,
    chargeVal: edgeCharge + 4,
    voyAmount: edgeAmount + 5,
    amountVal: edgeAmount + 6,
    remarks: origLastCol + 6 + 1,
  };

  // New column -> client column whose look (header + data styles) it copies.
  const lookFrom: [number, number][] = [
    [out.voyTenant, colName],
    [out.tenantVal, colName],
    [out.voyCharge, colCharge],
    [out.chargeVal, colCharge],
    [out.voyAmount, colAmount],
    [out.amountVal, colAmount],
    [out.remarks, colName],
  ];
  for (const [target, from] of lookFrom) {
    for (let r = headerTop; r <= lastRowAbs; r++) {
      const st = bandStyles.get(`${r}:${from}`);
      if (st) {
        applyStyleSnapshot(srcWs.getCell(r, target), st);
      }
    }
    // Same header height as the client's own headers (they are merged over several rows).
    if (headerIsMerged) {
      try {
        srcWs.mergeCells(headerTop, target, headerBottom, target);
      } catch (err) {
        console.warn('[ClientValidationReport] could not merge new header cell', target, err);
      }
    }
  }

  const labels: [number, string][] = [
    [out.voyTenant, CP_NEW_HEADERS.voyagerTenant],
    [out.tenantVal, CP_NEW_HEADERS.tenantValidation],
    [out.voyCharge, CP_NEW_HEADERS.voyagerCharge],
    [out.chargeVal, CP_NEW_HEADERS.chargeValidation],
    [out.voyAmount, CP_NEW_HEADERS.voyagerCurrent],
    [out.amountVal, CP_NEW_HEADERS.amountValidation],
    [out.remarks, CP_NEW_HEADERS.remarks],
  ];
  for (const [col, text] of labels) {
    const cell = srcWs.getCell(labelRow, col);
    cell.value = text;
    cell.alignment = { ...(cell.alignment ?? {}), horizontal: 'center', vertical: 'middle', wrapText: true };
  }

  // Column widths.
  const wName = widths.get(colName) ?? 20;
  const wCharge = widths.get(colCharge) ?? 16;
  const wAmount = widths.get(colAmount) ?? 12;
  srcWs.getColumn(out.voyTenant).width = Math.max(wName, 30);
  srcWs.getColumn(out.tenantVal).width = 16;
  srcWs.getColumn(out.voyCharge).width = Math.max(wCharge, 22);
  srcWs.getColumn(out.chargeVal).width = 22;
  srcWs.getColumn(out.voyAmount).width = Math.max(wAmount, 22);
  srcWs.getColumn(out.amountVal).width = 18;
  srcWs.getColumn(out.remarks).width = 90;

  // Print layout: landscape, one page wide, headers repeated.
  applyReportPrintLayout(srcWs, headerTop, Math.max(headerBottom, labelRow));

  // ---- Data rows ----------------------------------------------------------------------------
  let lookup: ReturnType<typeof createVoyagerLineLookup> | null = null;
  const voyagerAt = (voyRow: number): VoyagerDisplay => ({
    tenant: voyRow > 0 ? cleanTrim(validationSheet.get(voyRow, SHEET_COL_VOY_NAME)) : '',
    charge: voyRow > 0 ? cleanTrim(validationSheet.get(voyRow, SHEET_COL_VOY_CHARGE)) : '',
    current: voyRow > 0 ? parseAmountPreserveSign(validationSheet.get(voyRow, CP_COL_VOY_CURRENT)) : null,
  });

  // Tenant of the current group: continuation lines of a tenant carry no Apt Nbr / Name.
  let groupUnit = '';
  let groupName = '';
  let n = 0;
  for (let r = hdrRow + 1; r <= lastDataRow; r++) {
    const unitText = cleanTrim(clientAdapter.getText(r, colMap[0]));
    const nameText = cleanTrim(clientAdapter.getText(r, colMap[1]));
    const chargeText = cleanTrim(clientAdapter.getText(r, colMap[2]));
    const isTotal = /\btotal\b/i.test(`${unitText} ${nameText} ${chargeText}`);
    if (unitText !== '' && !isTotal) {
      groupUnit = unitText;
      groupName = nameText;
    }
    if (isConfiguredHeaderRow(clientAdapter, r, colMap, hdrs) || amountColumnsBothBlankOrZero(clientAdapter, r, colMap)) {
      continue;
    }
    n += 1;
    const validationRow = 7 + n - 1;
    const absRow = r + originRow;

    let tenant = '';
    let voyCharge = '';
    let voyCurrent: number | null = null;
    let tenantVal = '';
    let chargeVal = '';
    let amountVal = '';
    let remarks = '';

    const row = rowByValidationRow.get(validationRow);
    const rowMatchesClient =
      row !== undefined &&
      (unitText === '' ||
        row.sourceUnit === '' ||
        normalizeChargePrepayUnitKey(row.sourceUnit) === normalizeChargePrepayUnitKey(unitText));
    if (row && rowMatchesClient) {
      placed.add(validationRow);
      tenant = row.voyagerPersonName;
      voyCharge = row.voyagerChargeLabel ?? '';
      voyCurrent = row.voyagerCurrentAmount ? parseAmountPreserveSign(row.voyagerCurrentAmount) : null;
      tenantVal = row.tenantValidation ?? '';
      chargeVal = row.chargeValidation ?? '';
      amountVal = row.amountValidation ?? '';
      remarks = row.comments ?? '';
    } else if (!isTotal && unitText === '' && chargeText !== '' && groupUnit !== '') {
      // Additional receivable of the same tenant: display-only Voyager info (not validated).
      lookup ??= createVoyagerLineLookup(validationSheet, configSheet);
      const hit = lookup(groupUnit, groupName, chargeText, clientAdapter.get(r, colMap[3]));
      const v = voyagerAt(hit.row);
      tenant = v.tenant || hit.nameHint;
      voyCharge = v.charge;
      voyCurrent = v.current;
    }

    // Only cells with content are written (total / spacer rows stay exactly as the client has them).
    if (tenant !== '') {
      putValue(srcWs.getCell(absRow, out.voyTenant), tenant);
    }
    if (voyCharge !== '') {
      putValue(srcWs.getCell(absRow, out.voyCharge), voyCharge);
    }
    if (voyCurrent !== null) {
      const cur = srcWs.getCell(absRow, out.voyAmount);
      putValue(cur, voyCurrent);
      cur.numFmt = AMOUNT_FORMAT;
      cur.alignment = { ...(cur.alignment ?? {}), horizontal: 'right', vertical: 'middle' };
    }
    const flags: [number, string][] = [
      [out.tenantVal, tenantVal],
      [out.chargeVal, chargeVal],
      [out.amountVal, amountVal],
    ];
    for (const [col, flag] of flags) {
      if (flag === 'TRUE' || flag === 'FALSE') {
        const cell = srcWs.getCell(absRow, col);
        putValue(cell, flag);
        cell.fill = flag === 'TRUE' ? PASS_FILL : FAIL_FILL;
        cell.alignment = { ...(cell.alignment ?? {}), horizontal: 'center', vertical: 'middle' };
      }
    }
    if (remarks !== '') {
      const remarkCell = srcWs.getCell(absRow, out.remarks);
      putValue(remarkCell, remarks);
      remarkCell.alignment = { ...(remarkCell.alignment ?? {}), horizontal: 'left', vertical: 'middle' };
    }
  }

  fillExportStats(stats, reportRows, placed);

  const buffer = await writeWorkbookBuffer(wb);
  assertValidXlsxBuffer(buffer);
  return buffer;
}
