import { cleanTrim, strCompare } from './excel-common';
import { personNamesMatch, stripPersonNameSuffixForCompare } from './person-name.helpers';
import {
  chargePrepayChargesMatch,
  CP_DEST_START_ROW,
  normalizeChargeCompareText,
  parseAmountPreserveSign,
} from './charge-prepay.helpers';
import type { WorksheetAdapter } from './worksheet-adapter';

/** Default rounding tolerance for amount comparison (cents). Overridable via Config "Amount Tolerance". */
export const CP_DEFAULT_AMOUNT_TOLERANCE = 0.005;

/** Source block H:K, Voyager block M:Q of the Charge & Prepay sheet. */
const COL_SRC_UNIT = 8;
const COL_SRC_NAME = 9;
const COL_SRC_CHARGE = 10;
const COL_SRC_AMOUNT = 11;
const COL_VOY_UNIT = 13;
const COL_VOY_NAME = 14;
const COL_VOY_CHARGE = 16;
const COL_VOY_AMOUNT = 17;

export const CP_REASON = {
  unit: 'Unit mismatch',
  tenant: 'Tenant mismatch',
  charge: 'Charge code mismatch',
  amount: 'Amount mismatch',
  missingVoyager: 'Missing in Voyager',
  missingSource: 'Missing in Source',
} as const;

// ───────────────────────── normalisation ─────────────────────────

/**
 * Unit compare key: trims, ignores case and spaces, drops leading zeros of every number
 * ("03" = "3" = " 3 ", "A-03" = "A-3") and a trailing ".0".
 */
export function normalizeChargePrepayUnitKey(unit: unknown): string {
  let s = cleanTrim(String(unit ?? '')).toUpperCase().replace(/\s+/g, '');
  s = s.replace(/^#/, '');
  s = s.replace(/^(\d+)\.0+$/, '$1');
  s = s.replace(/(^|[^0-9])0+(?=[0-9])/g, '$1');
  return s;
}

/** Name text with accents / punctuation normalised so "O'Brien", "Obrien" and "José"/"Jose" agree. */
function foldNameSpecialChars(name: string): string {
  return stripPersonNameSuffixForCompare(name)
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/[.'’`"]/g, '')
    .replace(/[-_/\\]/g, ' ')
    .replace(/\s*,\s*/g, ', ')
    .replace(/\s+/g, ' ')
    .trim();
}

/** Tenant names match: First Last ↔ Last, First, any case / spacing / punctuation / middle initial. */
export function chargePrepayTenantsMatch(a: unknown, b: unknown): boolean {
  const sa = String(a ?? '');
  const sb = String(b ?? '');
  if (personNamesMatch(sa, sb)) {
    return true;
  }
  return personNamesMatch(foldNameSpecialChars(sa), foldNameSpecialChars(sb));
}

function toNumber(v: unknown): number {
  return parseAmountPreserveSign(v) ?? 0;
}

export function chargePrepayAmountsEqual(a: unknown, b: unknown, tolerance: number): boolean {
  return Math.abs(toNumber(a) - toNumber(b)) <= tolerance + 1e-9;
}

function fmtMoney(v: unknown): string {
  return toNumber(v).toFixed(2);
}

/** Config "Amount Tolerance" (label in column A, value in B, rows 36–80); default is half a cent. */
export function readChargePrepayTolerance(wsCfg: WorksheetAdapter): number {
  for (let r = 36; r <= 80; r++) {
    if (/amount\s*tolerance/i.test(cleanTrim(wsCfg.get(r, 1) ?? ''))) {
      const n = parseAmountPreserveSign(wsCfg.get(r, 2));
      if (n !== null && n >= 0) {
        return n;
      }
    }
  }
  return CP_DEFAULT_AMOUNT_TOLERANCE;
}

/** Voyager charge codes the Config mapping (M:O) lists for a source charge; empty when unmapped. */
export function mappedVoyagerCodes(sourceCharge: string, wsCfg: WorksheetAdapter): string[] {
  const sj = cleanTrim(sourceCharge);
  const out: string[] = [];
  const lastR = wsCfg.lastUsedRowInCol(13);
  for (let rr = 1; rr <= lastR; rr++) {
    const cellSrc = cleanTrim(wsCfg.get(rr, 13) ?? '');
    if (cellSrc !== '' && strCompare(normalizeChargeCompareText(cellSrc), normalizeChargeCompareText(sj))) {
      const v = cleanTrim(wsCfg.get(rr, 15) ?? '');
      if (v !== '') {
        out.push(v);
      }
    }
  }
  return out;
}

// ───────────────────────── comparison ─────────────────────────

interface SrcRec {
  row: number;
  unit: string;
  unitKey: string;
  tenant: string;
  charge: string;
  amount: unknown;
}

interface VoyRec {
  row: number;
  unit: string;
  unitKey: string;
  tenant: string;
  charge: string;
  amount: unknown;
}

export interface ChargePrepaySourceResult {
  row: number;
  tenantOk: boolean;
  chargeOk: boolean;
  amountOk: boolean;
  /** Empty when everything matched. */
  remark: string;
  matchedVoyagerRows: number[];
  /**
   * Display only (report columns): the Voyager row that best represents this source line —
   * amount match, else charge match, else same tenant, else same tenant in another unit. 0 = none.
   */
  voyagerRow: number;
  /** Display only: Voyager tenant name(s) living in the source unit when no tenant matched. */
  voyagerNameHint: string;
}

export interface ChargePrepayVoyagerOnlyResult {
  row: number;
  remark: string;
}

/** One line of the per-row debug trace (what was compared and why a row failed). */
export interface ChargePrepayTraceRow {
  'Source Unit': string;
  'Voyager Apt Number': string;
  'Source Tenant': string;
  'Voyager Tenant': string;
  'Receivable Type': string;
  'Mapped Charge Code': string;
  'Source Amount': string;
  'Voyager Amount': string;
  'Validation Result': 'TRUE' | 'FALSE';
  'Failure Reason': string;
}

export interface ChargePrepayComparison {
  /** Structured per-row trace (also logged by the macro as a console table). */
  trace: ChargePrepayTraceRow[];
  tolerance: number;
  source: ChargePrepaySourceResult[];
  voyagerOnly: ChargePrepayVoyagerOnlyResult[];
  /** Source rows with at least one FALSE check + Voyager rows missing from the source. */
  discrepancies: number;
  debug: string[];
}

/**
 * Report-only lookup of the Voyager line (M:Q) for a client receivable line — used for continuation
 * rows of a tenant (blank Apt Nbr / Name) that the validation itself does not evaluate.
 * Returns the sheet row of the best Voyager line (charge + amount match, then charge match, then
 * tenant match) or 0, plus the tenant names living in the unit when nobody matched.
 */
export function createVoyagerLineLookup(
  ws: WorksheetAdapter,
  wsCfg: WorksheetAdapter,
): (unit: string, tenant: string, charge: string, amount: unknown) => { row: number; nameHint: string } {
  const tolerance = readChargePrepayTolerance(wsCfg);
  const lastVoy = Math.max(
    ws.lastUsedRowInCol(COL_VOY_UNIT),
    ws.lastUsedRowInCol(COL_VOY_NAME),
    ws.lastUsedRowInCol(COL_VOY_CHARGE),
    CP_DEST_START_ROW - 1,
  );
  const byUnit = new Map<string, VoyRec[]>();
  for (let v = CP_DEST_START_ROW; v <= lastVoy; v++) {
    const unit = cleanTrim(ws.getText(v, COL_VOY_UNIT));
    if (unit === '') {
      continue;
    }
    const rec: VoyRec = {
      row: v,
      unit,
      unitKey: normalizeChargePrepayUnitKey(unit),
      tenant: cleanTrim(ws.get(v, COL_VOY_NAME) ?? ''),
      charge: cleanTrim(ws.get(v, COL_VOY_CHARGE) ?? ''),
      amount: ws.get(v, COL_VOY_AMOUNT),
    };
    const list = byUnit.get(rec.unitKey);
    if (list) {
      list.push(rec);
    } else {
      byUnit.set(rec.unitKey, [rec]);
    }
  }
  return (unit, tenant, charge, amount) => {
    const unitRows = byUnit.get(normalizeChargePrepayUnitKey(unit)) ?? [];
    const cand = unitRows.filter((v) => chargePrepayTenantsMatch(tenant, v.tenant));
    if (cand.length === 0) {
      return {
        row: 0,
        nameHint: [...new Set(unitRows.map((v) => v.tenant).filter((n) => n !== ''))].join(' / '),
      };
    }
    const chargeRows = cand.filter((v) => chargePrepayChargesMatch(charge, v.charge, wsCfg));
    const pool = chargeRows.length > 0 ? chargeRows : cand;
    const exact = pool.find((v) => chargePrepayAmountsEqual(amount, v.amount, tolerance));
    return { row: (exact ?? pool[0]).row, nameHint: '' };
  };
}

function readSource(ws: WorksheetAdapter, lastRow: number): SrcRec[] {
  const out: SrcRec[] = [];
  for (let r = CP_DEST_START_ROW; r <= lastRow; r++) {
    if (cleanTrim(ws.get(r, COL_SRC_UNIT) ?? '') === '') {
      continue;
    }
    const unit = cleanTrim(ws.getText(r, COL_SRC_UNIT));
    out.push({
      row: r,
      unit,
      unitKey: normalizeChargePrepayUnitKey(unit),
      tenant: cleanTrim(ws.get(r, COL_SRC_NAME) ?? ''),
      charge: cleanTrim(ws.get(r, COL_SRC_CHARGE) ?? ''),
      amount: ws.get(r, COL_SRC_AMOUNT),
    });
  }
  return out;
}

function voyagerRowHasDetail(ws: WorksheetAdapter, r: number): boolean {
  return (
    cleanTrim(ws.get(r, COL_VOY_UNIT) ?? '') !== '' ||
    cleanTrim(ws.get(r, COL_VOY_NAME) ?? '') !== '' ||
    cleanTrim(ws.get(r, COL_VOY_CHARGE) ?? '') !== '' ||
    cleanTrim(ws.get(r, COL_VOY_AMOUNT) ?? '') !== ''
  );
}

/**
 * Compares every source row (H:K) with the Voyager rows (M:Q) of the Charge & Prepay sheet.
 *
 * Tenant = unit (normalised) AND tenant name (normalised). Charge code uses the Config mapping
 * (M:O) exactly like the macro tool. Amount compares numeric values within the tolerance; several
 * charge lines of one tenant that map to the same Voyager code are also compared as a group
 * (sum of source lines vs sum of Voyager lines) so split charges are not flagged falsely.
 */
export function compareChargePrepay(ws: WorksheetAdapter, wsCfg: WorksheetAdapter): ChargePrepayComparison {
  const tolerance = readChargePrepayTolerance(wsCfg);
  const lastSrc = Math.max(ws.lastUsedRowInCol(COL_SRC_UNIT), CP_DEST_START_ROW - 1);
  const lastVoy = Math.max(
    ws.lastUsedRowInCol(COL_VOY_UNIT),
    ws.lastUsedRowInCol(COL_VOY_NAME),
    ws.lastUsedRowInCol(COL_VOY_CHARGE),
    ws.lastUsedRowInCol(COL_VOY_AMOUNT),
    CP_DEST_START_ROW - 1,
  );

  const sources = readSource(ws, lastSrc);

  const voyAll: VoyRec[] = [];
  const voyByUnit = new Map<string, VoyRec[]>();
  const voyRowsWithDetail: number[] = [];
  for (let v = CP_DEST_START_ROW; v <= lastVoy; v++) {
    if (!voyagerRowHasDetail(ws, v)) {
      continue;
    }
    voyRowsWithDetail.push(v);
    const unit = cleanTrim(ws.getText(v, COL_VOY_UNIT));
    if (unit === '') {
      continue; // cannot be matched to a unit (macro skips these too)
    }
    const rec: VoyRec = {
      row: v,
      unit,
      unitKey: normalizeChargePrepayUnitKey(unit),
      tenant: cleanTrim(ws.get(v, COL_VOY_NAME) ?? ''),
      charge: cleanTrim(ws.get(v, COL_VOY_CHARGE) ?? ''),
      amount: ws.get(v, COL_VOY_AMOUNT),
    };
    voyAll.push(rec);
    const list = voyByUnit.get(rec.unitKey);
    if (list) {
      list.push(rec);
    } else {
      voyByUnit.set(rec.unitKey, [rec]);
    }
  }

  const debug: string[] = [];
  const trace: ChargePrepayTraceRow[] = [];
  const matchedVoy = new Set<number>();
  const results: ChargePrepaySourceResult[] = [];

  for (const s of sources) {
    const unitRows = voyByUnit.get(s.unitKey) ?? [];
    const cand = unitRows.filter((v) => chargePrepayTenantsMatch(s.tenant, v.tenant));
    const result: ChargePrepaySourceResult = {
      row: s.row,
      tenantOk: false,
      chargeOk: false,
      amountOk: false,
      remark: '',
      matchedVoyagerRows: [],
      voyagerRow: 0,
      voyagerNameHint: '',
    };
    let compared = '';

    if (cand.length === 0) {
      const sameTenantOtherUnit = voyAll.filter((v) => chargePrepayTenantsMatch(s.tenant, v.tenant));
      if (sameTenantOtherUnit.length > 0) {
        result.voyagerRow = sameTenantOtherUnit[0].row;
        const units = [...new Set(sameTenantOtherUnit.map((v) => v.unit))].join(', ');
        result.remark = `${CP_REASON.unit}: Source unit "${s.unit}" does not match Voyager unit "${units}" for tenant "${s.tenant}".`;
      } else if (unitRows.length > 0) {
        result.voyagerNameHint = [...new Set(unitRows.map((v) => v.tenant).filter((n) => n !== ''))].join(' / ');
        const names = [...new Set(unitRows.map((v) => v.tenant))].join('; ');
        result.remark = `${CP_REASON.tenant}: Source tenant "${s.tenant}" does not match Voyager tenant "${names}" in unit "${s.unit}".`;
      } else {
        result.remark = `${CP_REASON.missingVoyager}: no Voyager record for unit "${s.unit}" / tenant "${s.tenant}".`;
      }
      compared = 'unit/tenant: no Voyager candidate';
    } else {
      result.tenantOk = true;
      result.voyagerRow = cand[0].row;
      const chargeRows = cand.filter((v) => chargePrepayChargesMatch(s.charge, v.charge, wsCfg));
      if (chargeRows.length > 0) {
        result.voyagerRow = chargeRows[0].row;
      }
      if (chargeRows.length === 0) {
        const expected = mappedVoyagerCodes(s.charge, wsCfg);
        const found = [...new Set(cand.map((v) => v.charge || '(blank)'))].join(', ');
        result.remark =
          `${CP_REASON.charge}: Source charge "${s.charge || '(blank)'}"` +
          (expected.length ? ` maps to Voyager "${expected.join(' / ')}"` : ' has no mapping') +
          ` but Voyager has "${found}" for this tenant.`;
        compared = `charge: "${s.charge}" vs [${found}]`;
      } else {
        result.chargeOk = true;
        const exact = chargeRows.filter((v) => chargePrepayAmountsEqual(s.amount, v.amount, tolerance));
        if (exact.length > 0) {
          result.amountOk = true;
          result.matchedVoyagerRows = exact.map((v) => v.row);
          result.voyagerRow = exact[0].row;
          exact.forEach((v) => matchedVoy.add(v.row));
          compared = `amount: ${fmtMoney(s.amount)} = ${fmtMoney(exact[0].amount)}`;
        } else {
          // Group the tenant's lines that map to the same Voyager code(s): Σ source ↔ Σ Voyager.
          const groupSrc = sources.filter(
            (o) =>
              o.unitKey === s.unitKey &&
              chargePrepayTenantsMatch(o.tenant, s.tenant) &&
              chargeRows.some((v) => chargePrepayChargesMatch(o.charge, v.charge, wsCfg)),
          );
          const sumSrc = groupSrc.reduce((t, o) => t + toNumber(o.amount), 0);
          const sumVoy = chargeRows.reduce((t, v) => t + toNumber(v.amount), 0);
          // Split charges: several source lines vs one Voyager line, or one source line vs several.
          if ((groupSrc.length > 1 || chargeRows.length > 1) && Math.abs(sumSrc - sumVoy) <= tolerance + 1e-9) {
            result.amountOk = true;
            result.matchedVoyagerRows = chargeRows.map((v) => v.row);
            chargeRows.forEach((v) => matchedVoy.add(v.row));
            compared = `grouped amount: Σ source ${sumSrc.toFixed(2)} = Σ Voyager ${sumVoy.toFixed(2)}`;
          } else {
            const voyAmounts = chargeRows.map((v) => fmtMoney(v.amount)).join(' / ');
            result.remark =
              `${CP_REASON.amount}: Source ${fmtMoney(s.amount)} does not match Voyager ${voyAmounts}` +
              ` (charge "${s.charge}" → "${chargeRows[0].charge}"` +
              `${tolerance > CP_DEFAULT_AMOUNT_TOLERANCE ? `, tolerance ${tolerance}` : ''}).`;
            compared = `amount: ${fmtMoney(s.amount)} vs [${voyAmounts}]`;
          }
        }
      }
    }

    results.push(result);
    const shown = result.voyagerRow > 0 ? result.voyagerRow : 0;
    trace.push({
      'Source Unit': s.unit,
      'Voyager Apt Number': shown > 0 ? cleanTrim(ws.getText(shown, COL_VOY_UNIT)) : '',
      'Source Tenant': s.tenant,
      'Voyager Tenant': shown > 0 ? cleanTrim(ws.get(shown, COL_VOY_NAME) ?? '') : result.voyagerNameHint,
      'Receivable Type': s.charge,
      'Mapped Charge Code': mappedVoyagerCodes(s.charge, wsCfg).join(' / '),
      'Source Amount': fmtMoney(s.amount),
      'Voyager Amount': shown > 0 ? fmtMoney(ws.get(shown, COL_VOY_AMOUNT)) : '',
      'Validation Result': result.tenantOk && result.chargeOk && result.amountOk ? 'TRUE' : 'FALSE',
      'Failure Reason': result.remark,
    });
    debug.push(
      `row ${s.row} | source {unit:"${s.unit}", tenant:"${s.tenant}", charge:"${s.charge}", amount:${fmtMoney(s.amount)}}` +
        ` | voyager rows [${(result.matchedVoyagerRows.length ? result.matchedVoyagerRows : cand.map((v) => v.row)).join(',')}]` +
        ` | tenant=${result.tenantOk} charge=${result.chargeOk} amount=${result.amountOk}` +
        ` | ${compared}` +
        (result.remark ? ` | REASON: ${result.remark}` : ' | OK'),
    );
  }

  // Voyager rows that no source line accounts for.
  const srcByUnit = new Map<string, SrcRec[]>();
  for (const s of sources) {
    const list = srcByUnit.get(s.unitKey);
    if (list) {
      list.push(s);
    } else {
      srcByUnit.set(s.unitKey, [s]);
    }
  }
  const voyagerOnly: ChargePrepayVoyagerOnlyResult[] = [];
  const voyRecByRow = new Map(voyAll.map((v) => [v.row, v]));
  for (const row of voyRowsWithDetail) {
    if (matchedVoy.has(row)) {
      continue;
    }
    const v = voyRecByRow.get(row);
    let remark: string;
    if (!v) {
      remark = `${CP_REASON.missingSource}: Voyager record has no unit.`;
    } else {
      const unitSources = srcByUnit.get(v.unitKey) ?? [];
      const sameTenant = unitSources.filter((s) => chargePrepayTenantsMatch(s.tenant, v.tenant));
      if (sameTenant.length === 0) {
        const elsewhere = sources.filter((s) => chargePrepayTenantsMatch(s.tenant, v.tenant));
        if (elsewhere.length > 0) {
          const units = [...new Set(elsewhere.map((s) => s.unit))].join(', ');
          remark = `${CP_REASON.missingSource}: ${CP_REASON.unit.toLowerCase()} — tenant "${v.tenant}" is in Source under unit "${units}", Voyager has unit "${v.unit}".`;
        } else if (unitSources.length > 0) {
          remark = `${CP_REASON.missingSource}: ${CP_REASON.tenant.toLowerCase()} — Source unit "${v.unit}" has "${[...new Set(unitSources.map((s) => s.tenant))].join('; ')}", not "${v.tenant}".`;
        } else {
          remark = `${CP_REASON.missingSource}: no Source record for unit "${v.unit}" / tenant "${v.tenant}".`;
        }
      } else {
        const chargeSources = sameTenant.filter((s) => chargePrepayChargesMatch(s.charge, v.charge, wsCfg));
        if (chargeSources.length === 0) {
          remark = `${CP_REASON.missingSource}: ${CP_REASON.charge.toLowerCase()} — Voyager charge "${v.charge || '(blank)'}" has no matching Source charge for this tenant.`;
        } else {
          remark = `${CP_REASON.amount}: Voyager ${fmtMoney(v.amount)} does not match Source ${chargeSources.map((s) => fmtMoney(s.amount)).join(' / ')} (charge "${v.charge}").`;
        }
      }
    }
    voyagerOnly.push({ row, remark });
    trace.push({
      'Source Unit': '',
      'Voyager Apt Number': cleanTrim(ws.getText(row, COL_VOY_UNIT)),
      'Source Tenant': '',
      'Voyager Tenant': cleanTrim(ws.get(row, COL_VOY_NAME) ?? ''),
      'Receivable Type': '',
      'Mapped Charge Code': cleanTrim(ws.get(row, COL_VOY_CHARGE) ?? ''),
      'Source Amount': '',
      'Voyager Amount': fmtMoney(ws.get(row, COL_VOY_AMOUNT)),
      'Validation Result': 'FALSE',
      'Failure Reason': remark,
    });
    debug.push(`voyager row ${row} | no matching source | REASON: ${remark}`);
  }

  const failedSource = results.filter((r) => !(r.tenantOk && r.chargeOk && r.amountOk)).length;
  return {
    trace,
    tolerance,
    source: results,
    voyagerOnly,
    discrepancies: failedSource + voyagerOnly.length,
    debug,
  };
}
