import { cleanTrim, colLetterToIndex } from './excel-common';
import type {
  ClientValidationReportRow,
  ClientValidationStatus,
} from '../models/client-validation-report.models';
import type { WorksheetAdapter } from './worksheet-adapter';
import { normalizePersonNameForCompare, personNamesMatch } from './person-name.helpers';
import { normalizeBostonPostUnitKey } from './tenant-name.helpers';
import { parseLeaseChargeAmount } from '../services/macros/lease-charges.helpers';

/** Voyager charge codes the client Rent / Subsidy columns validate against. */
export const VOYAGER_RENT_CODE = 'RENT';
export const VOYAGER_SUBSIDY_CODE = 'SUBRNT';

export const LEASE_MSG_PASS = 'Rent and Subsidy matched successfully.';
export const LEASE_MSG_NOT_FOUND = 'Matching resident was not found in Voyager Lease Charges report.';
export const LEASE_MSG_UNIT = 'Client Unit and Voyager Unit do not match.';

export const LEASE_MSG_SUBRNT_NOT_FOUND = 'No matching SUBRNT charge found in Voyager data.';
export const LEASE_MSG_SUBSIDY_PASS = 'Subsidy matched successfully.';

const AMOUNT_EPSILON = 0.005;

/** Comment for the Subsidy charge line itself (client Subsidy ↔ Voyager SUBRNT). */
export function subsidyLineComment(row: ClientValidationReportRow): string {
  if (!row.voyagerSubsidyRow) {
    return LEASE_MSG_SUBRNT_NOT_FOUND;
  }
  const client = parseLeaseChargeAmount(row.subsidy) ?? 0;
  const voyager = parseLeaseChargeAmount(row.voyagerSubsidyAmount) ?? 0;
  if (Math.abs(client - voyager) < AMOUNT_EPSILON) {
    return LEASE_MSG_SUBSIDY_PASS;
  }
  return `Client Subsidy (${client.toFixed(2)}) does not match Voyager ${VOYAGER_SUBSIDY_CODE} amount (${voyager.toFixed(2)}).`;
}

export function isVacantName(name: unknown): boolean {
  return /vacant/i.test(String(name ?? ''));
}

/** Resident names match (global name normalisation) — or both are the VACANT placeholder. */
export function leaseResidentNamesMatch(a: unknown, b: unknown): boolean {
  const va = isVacantName(a);
  const vb = isVacantName(b);
  if (va || vb) {
    return va && vb;
  }
  return personNamesMatch(a, b);
}

function fmt2(n: number | null | undefined): string {
  return n === null || n === undefined ? '' : n.toFixed(2);
}

function amountsClose(a: number, b: number): boolean {
  return Math.abs(a - b) < AMOUNT_EPSILON;
}

function upperCode(v: unknown): string {
  return cleanTrim(v).toUpperCase();
}

function classifySourceCharge(label: string, mappedCode: string): 'rent' | 'subsidy' | null {
  const code = upperCode(mappedCode);
  if (code === VOYAGER_RENT_CODE) {
    return 'rent';
  }
  if (code === VOYAGER_SUBSIDY_CODE) {
    return 'subsidy';
  }
  const l = cleanTrim(label).toLowerCase();
  if (l === 'rent') {
    return 'rent';
  }
  if (l.includes('subsid')) {
    return 'subsidy';
  }
  return null;
}

interface SourceGroup {
  unit: string;
  name: string;
  rows: number[];
  rentRow: number;
  subsidyRow: number;
  rent: number | null;
  subsidy: number | null;
  manualComment: string;
}

interface VoyagerEntry {
  unit: string;
  unitKey: string;
  name: string;
  rows: number[];
  rentRow: number;
  subsidyRow: number;
  rent: number | null;
  subsidy: number | null;
}

function looksLikeTotalRow(unit: string, name: string, charge: string): boolean {
  return /total/i.test(charge) || /total/i.test(name) || /total/i.test(unit);
}

/** Voyager block (N–Q) grouped per unit + resident; RENT / SUBRNT amounts read individually (never summed). */
function buildVoyagerIndex(ws: WorksheetAdapter): {
  all: VoyagerEntry[];
  byUnit: Map<string, VoyagerEntry[]>;
} {
  const colN = colLetterToIndex('N');
  const colO = colLetterToIndex('O');
  const colP = colLetterToIndex('P');
  const colQ = colLetterToIndex('Q');
  const last = Math.max(ws.lastUsedRowInCol(colN), ws.lastUsedRowInCol(colO), 6);

  const byKey = new Map<string, VoyagerEntry>();
  const all: VoyagerEntry[] = [];
  const byUnit = new Map<string, VoyagerEntry[]>();

  for (let r = 7; r <= last; r++) {
    const unit = cleanTrim(ws.getText(r, colN));
    const name = cleanTrim(ws.get(r, colO));
    const charge = cleanTrim(ws.get(r, colP));
    if (unit === '' && name === '') {
      continue;
    }
    if (looksLikeTotalRow(unit, name, charge)) {
      continue;
    }
    const unitKey = normalizeBostonPostUnitKey(unit);
    const nameKey = isVacantName(name) ? 'vacant' : normalizePersonNameForCompare(name);
    const key = `${unitKey}|${nameKey}`;
    let entry = byKey.get(key);
    if (!entry) {
      entry = { unit, unitKey, name, rows: [], rentRow: 0, subsidyRow: 0, rent: null, subsidy: null };
      byKey.set(key, entry);
      all.push(entry);
      const list = byUnit.get(unitKey);
      if (list) {
        list.push(entry);
      } else {
        byUnit.set(unitKey, [entry]);
      }
    }
    entry.rows.push(r);
    const code = upperCode(charge);
    if (code === VOYAGER_RENT_CODE && entry.rentRow === 0) {
      entry.rentRow = r;
      entry.rent = parseLeaseChargeAmount(ws.get(r, colQ)) ?? 0;
    } else if (code === VOYAGER_SUBSIDY_CODE && entry.subsidyRow === 0) {
      entry.subsidyRow = r;
      entry.subsidy = parseLeaseChargeAmount(ws.get(r, colQ)) ?? 0;
    }
  }
  return { all, byUnit };
}

function joinLabels(labels: string[]): string {
  return `${labels.join(', ')}.`;
}

/**
 * Lease Charges client report rows: one per unit/resident.
 * Client Rent ↔ Voyager RENT amount, Client Subsidy ↔ Voyager SUBRNT amount (Total rows ignored,
 * amounts never combined). Reads the already-populated Lease Charges sheet — no new validation pass.
 */
export function extractLeaseChargesClientReportRows(ws: WorksheetAdapter): ClientValidationReportRow[] {
  const colI = colLetterToIndex('I');
  const colJ = colLetterToIndex('J');
  const colK = colLetterToIndex('K');
  const colL = colLetterToIndex('L');
  const colG = colLetterToIndex('G');
  const colZ = colLetterToIndex('Z');

  const groups = new Map<string, SourceGroup>();
  const last = Math.max(ws.lastUsedRowInCol(colI), ws.lastUsedRowInCol(colJ), 6);

  for (let r = 7; r <= last; r++) {
    const unit = cleanTrim(ws.getText(r, colI));
    const name = cleanTrim(ws.get(r, colJ));
    if (unit === '' && name === '') {
      continue;
    }
    if (looksLikeTotalRow(unit, name, cleanTrim(ws.get(r, colK)))) {
      continue;
    }
    const key = `${normalizeBostonPostUnitKey(unit)}|${isVacantName(name) ? 'vacant' : normalizePersonNameForCompare(name)}`;
    let g = groups.get(key);
    if (!g) {
      g = {
        unit,
        name,
        rows: [],
        rentRow: 0,
        subsidyRow: 0,
        rent: null,
        subsidy: null,
        manualComment: '',
      };
      groups.set(key, g);
    }
    g.rows.push(r);
    const remark = cleanTrim(ws.get(r, colG));
    // The generated 50059 import remark is informational — only user-entered remarks override the comment.
    if (remark !== '' && g.manualComment === '' && !/50059/.test(remark)) {
      g.manualComment = remark;
    }
    const kind = classifySourceCharge(cleanTrim(ws.get(r, colK)), cleanTrim(ws.get(r, colZ)));
    const amt = parseLeaseChargeAmount(ws.get(r, colL)) ?? 0;
    if (kind === 'rent' && g.rentRow === 0) {
      g.rentRow = r;
      g.rent = amt;
    } else if (kind === 'subsidy' && g.subsidyRow === 0) {
      g.subsidyRow = r;
      g.subsidy = amt;
    }
  }

  const voy = buildVoyagerIndex(ws);
  const rows: ClientValidationReportRow[] = [];

  for (const g of groups.values()) {
    const unitKey = normalizeBostonPostUnitKey(g.unit);
    const vacant = isVacantName(g.name);

    let entry = (voy.byUnit.get(unitKey) ?? []).find((e) => leaseResidentNamesMatch(g.name, e.name));
    let unitMismatch = false;
    if (!entry && !vacant) {
      entry = voy.all.find((e) => e.unitKey !== unitKey && leaseResidentNamesMatch(g.name, e.name));
      unitMismatch = !!entry;
    }

    const clientRent = g.rent ?? 0;
    const clientSubsidy = g.subsidy ?? 0;

    let status: ClientValidationStatus = 'Fail';
    let comment = LEASE_MSG_NOT_FOUND;

    if (entry) {
      const voyRent = entry.rent ?? 0;
      const voySubsidy = entry.subsidy ?? 0;
      const rentBad = !amountsClose(clientRent, voyRent);
      const subsidyBad = !amountsClose(clientSubsidy, voySubsidy);
      const issueCount = Number(unitMismatch) + Number(rentBad) + Number(subsidyBad);

      if (issueCount === 0) {
        status = 'Pass';
        comment = LEASE_MSG_PASS;
      } else {
        status = unitMismatch || (rentBad && subsidyBad) ? 'Fail' : 'Partial';
        if (issueCount === 1) {
          if (unitMismatch) {
            comment = LEASE_MSG_UNIT;
          } else if (rentBad) {
            comment = `Rent mismatch. Client Rent (${fmt2(clientRent)}) does not match Voyager ${VOYAGER_RENT_CODE} amount (${entry.rent === null ? 'not found' : fmt2(entry.rent)}).`;
          } else {
            comment =
              entry.subsidy === null
                ? LEASE_MSG_SUBRNT_NOT_FOUND
                : `Subsidy mismatch. Client Subsidy (${fmt2(clientSubsidy)}) does not match Voyager ${VOYAGER_SUBSIDY_CODE} amount (${fmt2(entry.subsidy)}).`;
          }
        } else {
          const labels: string[] = [];
          if (unitMismatch) {
            labels.push('Unit mismatch');
          }
          if (rentBad) {
            labels.push('Rent mismatch');
          }
          if (subsidyBad) {
            labels.push('Subsidy mismatch');
          }
          comment = joinLabels(labels);
        }
      }
    }

    rows.push({
      sourceSheetRow: g.rows[0]!,
      sourceSheetRows: [...g.rows],
      voyagerSheetRow: entry?.rows[0] ?? 0,
      voyagerSheetRows: entry ? [...entry.rows] : [],
      voyagerRentRow: entry?.rentRow ?? 0,
      voyagerSubsidyRow: entry?.subsidyRow ?? 0,
      rentSheetRow: g.rentRow || undefined,
      subsidySheetRow: g.subsidyRow || undefined,
      sourceUnit: g.unit,
      voyagerUnit: entry?.unit ?? '',
      personName: g.name,
      voyagerPersonName: entry?.name ?? '',
      voyagerTenantCode: '',
      rent: fmt2(clientRent),
      voyagerRent: entry ? fmt2(entry.rent) : '',
      subsidy: fmt2(clientSubsidy),
      voyagerSubsidyAmount: entry ? fmt2(entry.subsidy) : '',
      validationStatus: status,
      comments: g.manualComment !== '' ? g.manualComment : comment,
    });
  }

  return rows;
}

/** Client rent-roll row → computed report row (unit + resident name). */
export function buildLeaseRowIndex(
  rows: ClientValidationReportRow[],
): (unit: string, name: string) => ClientValidationReportRow | undefined {
  const byUnit = new Map<string, ClientValidationReportRow[]>();
  for (const row of rows) {
    const k = normalizeBostonPostUnitKey(row.sourceUnit);
    const list = byUnit.get(k);
    if (list) {
      list.push(row);
    } else {
      byUnit.set(k, [row]);
    }
  }
  return (unit, name) =>
    (byUnit.get(normalizeBostonPostUnitKey(unit)) ?? []).find((row) =>
      leaseResidentNamesMatch(name, row.personName),
    );
}
