import { colLetterToIndex } from '../../utils/excel-common';
import { MATCH_GREEN, MATCH_RED } from '../../utils/macro-colors';
import {
  LEASE_MSG_SUBSIDY_PASS,
  extractLeaseChargesClientReportRows,
  subsidyLineComment,
} from '../../utils/client-validation-report.lease-charges.data';
import type { WorksheetAdapter } from '../../utils/worksheet-adapter';

/**
 * Rent / Subsidy comparison block on the Lease Charges result sheet (columns AB:AG):
 *   Client Rent ↔ Voyager RENT amount, Client Subsidy ↔ Voyager SUBRNT amount.
 * Values are written on the first source row of each unit / resident. Total rows are ignored and
 * RENT / SUBRNT are never combined. Shares one implementation with the Client Validation Report.
 */
export const LEASE_RENT_SUBSIDY_FIRST_COL = 'AB';
export const LEASE_RENT_SUBSIDY_HEADERS = [
  'Client Rent',
  'Voyager Rent',
  'Client Subsidy',
  'Voyager Subsidy Amount',
  'Rent/Subsidy Status',
  'Comments',
] as const;
export const LEASE_RENT_SUBSIDY_SECTION_TITLE = 'Rent & Subsidy Validation';

const GROUP_ROW = 5;
const HEADER_ROW = 6;
const FIRST_DATA_ROW = 7;

function blockColumns(): number[] {
  const first = colLetterToIndex(LEASE_RENT_SUBSIDY_FIRST_COL);
  return LEASE_RENT_SUBSIDY_HEADERS.map((_, i) => first + i);
}

/** Remove the rent / subsidy block (used when the sheet is cleared before a new validation run). */
export function clearLeaseRentSubsidyBlock(ws: WorksheetAdapter): void {
  const cols = blockColumns();
  let lastRow = FIRST_DATA_ROW;
  for (const c of cols) {
    lastRow = Math.max(lastRow, ws.lastUsedRowInCol(c));
  }
  for (let r = GROUP_ROW; r <= lastRow; r++) {
    for (const c of cols) {
      ws.set(r, c, null);
      ws.clearInteriorCell(r, c);
    }
  }
}

/**
 * Fill the rent / subsidy block and apply the strict rule on the YES/NO result:
 * a resident only stays "YES" when Client Rent = Voyager RENT AND Client Subsidy = Voyager SUBRNT.
 * (Never turns a NO into YES.)
 */
export function applyLeaseRentSubsidyComparison(ws: WorksheetAdapter): void {
  clearLeaseRentSubsidyBlock(ws);

  const rows = extractLeaseChargesClientReportRows(ws);
  if (rows.length === 0) {
    return;
  }

  const cols = blockColumns();
  ws.set(GROUP_ROW, cols[0], LEASE_RENT_SUBSIDY_SECTION_TITLE);
  LEASE_RENT_SUBSIDY_HEADERS.forEach((h, i) => ws.set(HEADER_ROW, cols[i], h));

  const colF = colLetterToIndex('F');

  for (const row of rows) {
    const first = row.sourceSheetRows?.[0] ?? row.sourceSheetRow;
    if (!first || first < FIRST_DATA_ROW) {
      continue;
    }
    ws.set(first, cols[0], row.rent ?? '');
    ws.set(first, cols[1], row.voyagerRent ?? '');
    ws.set(first, cols[2], row.subsidy ?? '');
    ws.set(first, cols[3], row.voyagerSubsidyAmount ?? '');
    ws.set(first, cols[4], row.validationStatus);
    ws.set(first, cols[5], row.comments ?? '');
    ws.setInterior(first, cols[4], row.validationStatus === 'Pass' ? MATCH_GREEN : MATCH_RED);

    // The Subsidy charge line gets its own result (Client Subsidy ↔ Voyager SUBRNT).
    if (row.subsidySheetRow && row.subsidySheetRow !== first) {
      const comment = subsidyLineComment(row);
      ws.set(row.subsidySheetRow, cols[4], comment === LEASE_MSG_SUBSIDY_PASS ? 'Pass' : 'Fail');
      ws.set(row.subsidySheetRow, cols[5], comment);
      ws.setInterior(
        row.subsidySheetRow,
        cols[4],
        comment === LEASE_MSG_SUBSIDY_PASS ? MATCH_GREEN : MATCH_RED,
      );
    }

    if (row.validationStatus !== 'Pass') {
      const targets = new Set<number>([first]);
      if (row.rentSheetRow) {
        targets.add(row.rentSheetRow);
      }
      if (row.subsidySheetRow) {
        targets.add(row.subsidySheetRow);
      }
      for (const r of targets) {
        const current = String(ws.get(r, colF) ?? '').toUpperCase();
        if (current === 'YES' || current === 'TRUE') {
          ws.set(r, colF, 'NO');
        }
      }
    }
  }
}
