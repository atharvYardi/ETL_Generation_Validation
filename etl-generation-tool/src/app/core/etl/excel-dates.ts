/**
 * Excel date serials <-> JS Dates (UTC fields hold the wall-clock value; no time-zone shifting anywhere).
 * Includes Excel's 1900 leap-year quirk: serial 60 is the non-existent 1900-02-29, so serials below 60 are one day
 * ahead of the 1899-12-30 base.
 */
const MS_PER_DAY = 86_400_000;
const BASE = Date.UTC(1899, 11, 30);

export function serialToDate(serial: number): Date {
  const days = Math.floor(serial);
  const frac = serial - days;
  const adj = serial < 61 ? days + 1 : days; // 1 -> 1900-01-01
  return new Date(BASE + adj * MS_PER_DAY + Math.round(frac * MS_PER_DAY));
}

export function dateToSerial(d: Date): number {
  const ms = d.getTime() - BASE;
  const days = Math.floor(ms / MS_PER_DAY);
  const frac = (ms - days * MS_PER_DAY) / MS_PER_DAY;
  const serial = days < 61 ? days - 1 : days;
  return serial + frac;
}

export function utcDate(y: number, m: number, d: number): Date {
  const dt = new Date(Date.UTC(2000, m - 1, d));
  dt.setUTCFullYear(y);
  return dt;
}

/**
 * A number as Excel shows and keeps it: 15 significant digits. Floating-point noise like 3427.7000000000003 (what the file or a
 * sum can hold) becomes 3427.7; every value that has fewer digits is returned unchanged.
 */
export function cleanNumber(n: number): number {
  return Number.isFinite(n) ? Number(n.toPrecision(15)) : n;
}

/** Dates are shown as m/d/yyyy with slashes and no leading zeros (6/12/2008), never dash separated. */
export function formatMdy(d: Date): string {
  return `${d.getUTCMonth() + 1}/${d.getUTCDate()}/${String(d.getUTCFullYear()).padStart(4, '0')}`;
}

const MONTHS = ['jan', 'feb', 'mar', 'apr', 'may', 'jun', 'jul', 'aug', 'sep', 'oct', 'nov', 'dec'];

/**
 * VBA `IsDate(string)` for the US locale, limited to the forms people actually type:
 * m/d/y, m-d-y, yyyy-mm-dd, "Mon d, yyyy", "d Mon yyyy". Returns null when VBA would say False.
 */
export function parseVbaDateString(raw: string): Date | null {
  const s = raw.trim();
  let m: RegExpMatchArray | null;
  const valid = (y: number, mo: number, d: number): Date | null => {
    if (mo < 1 || mo > 12 || d < 1 || d > 31) return null;
    const dt = utcDate(y, mo, d);
    return dt.getUTCMonth() === mo - 1 && dt.getUTCDate() === d ? dt : null;
  };
  const year2 = (y: number) => (y < 30 ? 2000 + y : y < 100 ? 1900 + y : y);
  if ((m = s.match(/^(\d{1,2})[/-](\d{1,2})[/-](\d{2}|\d{4})(?:\s+\d{1,2}:\d{2}(?::\d{2})?(?:\s*[AP]M)?)?$/i))) {
    return valid(year2(+m[3]), +m[1], +m[2]);
  }
  if ((m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})(?:[T\s].*)?$/))) return valid(+m[1], +m[2], +m[3]);
  if ((m = s.match(/^([A-Za-z]{3,9})\.?\s+(\d{1,2}),?\s+(\d{4})$/))) {
    const mi = MONTHS.indexOf(m[1].slice(0, 3).toLowerCase());
    return mi >= 0 ? valid(+m[3], mi + 1, +m[2]) : null;
  }
  if ((m = s.match(/^(\d{1,2})\s+([A-Za-z]{3,9})\.?,?\s+(\d{4})$/))) {
    const mi = MONTHS.indexOf(m[2].slice(0, 3).toLowerCase());
    return mi >= 0 ? valid(+m[3], mi + 1, +m[1]) : null;
  }
  return null;
}
