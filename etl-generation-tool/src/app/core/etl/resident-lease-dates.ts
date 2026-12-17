import { formatMdy, parseVbaDateString, utcDate } from './excel-dates';
import { vbaTrim } from './vba-helpers';

export const LEASE_TERM_DAYS = 365;
const DAY_MS = 86_400_000;

export function parseLeaseDate(v: string | number | Date): Date | null {
  return v instanceof Date ? v : typeof v === 'string' ? parseVbaDateString(vbaTrim(v)) : null;
}

export const midnightUtc = (d: Date): Date => utcDate(d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate());

export function addMonthsUtc(d: Date, months: number): Date {
  return utcDate(d.getUTCFullYear(), d.getUTCMonth() + 1 + months, d.getUTCDate());
}

export interface LeaseDateKeys {
  moveIn: string;
  sign: string;
  from: string;
  to: string;
}

export interface LeaseDateRow {
  cells: Map<string, { v: string | number | Date; text: boolean }>;
  dateFormat(k: string): void;
  put(k: string, v: string | number | Date, asText?: boolean): void;
}

export interface LeaseDerivation {
  row: LeaseDateRow;
  moveIn: Date;
  fields: string[];
  message: string;
  termError: boolean;
  beforeFrom: boolean;
}

const fmtDate = (d: Date): string => formatMdy(d);

/**
 * When Lease Sign / From / To are missing or not a valid date, derive from Move-In Date:
 * Sign and From <- Move-In; To <- Move-In + 365 days. Existing valid dates are kept.
 * Without Move-In, only blank To may still be filled from From + 1 year (macro fallback).
 */
export function deriveLeaseDatesFromMoveIn(rows: LeaseDateRow[], keys: LeaseDateKeys): LeaseDerivation[] {
  const result: LeaseDerivation[] = [];
  for (const row of rows) {
    const usable = (k: string): Date | null => {
      const c = row.cells.get(k);
      return c ? parseLeaseDate(c.v) : null;
    };
    const missing = (k: string): boolean => usable(k) === null;
    const miRaw = usable(keys.moveIn);
    if (!miRaw) {
      if (missing(keys.to)) {
        const from = usable(keys.from);
        if (from) {
          row.dateFormat(keys.to);
          row.put(keys.to, addMonthsUtc(from, 12));
        }
      }
      continue;
    }
    const moveIn = midnightUtc(miRaw);
    const fields: string[] = [];
    const parts: string[] = [];
    const set = (k: string, header: string, value: Date, how: string): void => {
      row.dateFormat(k);
      row.put(k, value);
      fields.push(header);
      parts.push(`${header} = ${fmtDate(value)} (${how})`);
    };

    if (missing(keys.sign)) set(keys.sign, 'Lease_Sign_Date', moveIn, 'Move-In Date');
    if (missing(keys.from)) set(keys.from, 'Lease_From_Date', moveIn, 'Move-In Date');
    let termError = false;
    let beforeFrom = false;
    if (missing(keys.to)) {
      const to = new Date(moveIn.getTime() + LEASE_TERM_DAYS * DAY_MS);
      set(keys.to, 'Lease_To_Date', to, `Move-In Date + ${LEASE_TERM_DAYS} days`);
      termError = Math.round((to.getTime() - moveIn.getTime()) / DAY_MS) !== LEASE_TERM_DAYS;
      const from = usable(keys.from);
      beforeFrom = from !== null && to.getTime() < midnightUtc(from).getTime();
    }
    if (fields.length > 0) {
      result.push({
        row,
        moveIn,
        fields,
        termError,
        beforeFrom,
        message: `Default lease dates derived from the Move-In Date ${fmtDate(moveIn)}: ${parts.join('; ')}.`,
      });
    }
  }
  return result;
}