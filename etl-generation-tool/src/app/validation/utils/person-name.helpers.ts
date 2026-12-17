import { cleanTrim, worksheetTrim } from './excel-common';

function collapseSpaces(s: string): string {
  return worksheetTrim(String(s).replace(/\s+/g, ' '));
}

/** Remove Voyager/status parentheticals for comparison only (display values unchanged elsewhere). */
export function stripPersonNameSuffixForCompare(name: string): string {
  let s = collapseSpaces(name);
  s = s.replace(/\s*\((?:Current|Past)\)\s*$/i, '');
  const p = s.indexOf('(');
  if (p > 0) {
    s = s.slice(0, p).trim();
  }
  return collapseSpaces(s);
}

function isMiddleInitialToken(part: string): boolean {
  const letters = part.replace(/\./g, '').trim();
  return letters.length === 1 && /^[A-Za-z]$/.test(letters);
}

function firstPartDropMiddleInitials(firstPart: string): string {
  return firstPart
    .split(/\s+/)
    .filter((w) => w !== '' && !isMiddleInitialToken(w))
    .join(' ');
}

function splitPersonNameForCompare(name: string): { firstPart: string; lastPart: string } {
  const s = stripPersonNameSuffixForCompare(name);
  if (s === '') {
    return { firstPart: '', lastPart: '' };
  }
  if (s.includes(',')) {
    const idx = s.indexOf(',');
    return {
      lastPart: cleanTrim(s.slice(0, idx)),
      firstPart: cleanTrim(s.slice(idx + 1)),
    };
  }
  const parts = s.split(/\s+/).filter(Boolean);
  if (parts.length === 1) {
    return { firstPart: '', lastPart: parts[0] };
  }
  return {
    lastPart: parts[parts.length - 1],
    firstPart: parts.slice(0, -1).join(' '),
  };
}

/**
 * Canonical compare key: "FIRST … LAST" (uppercase, collapsed spaces).
 * Comma form Last, First and space form First Last converge to the same key.
 */
export function normalizePersonNameForCompare(raw: unknown): string {
  const { firstPart, lastPart } = splitPersonNameForCompare(String(raw ?? ''));
  if (lastPart === '' && firstPart === '') {
    return '';
  }
  if (firstPart === '') {
    return lastPart.toUpperCase();
  }
  return collapseSpaces(`${firstPart} ${lastPart}`).toUpperCase();
}

/** Same as normalizePersonNameForCompare but drops single-letter middle initials in the first segment. */
export function normalizePersonNameForCompareDropMiddleInitials(raw: unknown): string {
  const { firstPart, lastPart } = splitPersonNameForCompare(String(raw ?? ''));
  if (lastPart === '' && firstPart === '') {
    return '';
  }
  const first = firstPartDropMiddleInitials(firstPart);
  if (first === '') {
    return lastPart.toUpperCase();
  }
  return collapseSpaces(`${first} ${lastPart}`).toUpperCase();
}

export function personNamesMatch(a: unknown, b: unknown): boolean {
  const ka = normalizePersonNameForCompare(a);
  const kb = normalizePersonNameForCompare(b);
  if (ka === '' || kb === '') {
    return false;
  }
  if (ka === kb) {
    return true;
  }
  return (
    normalizePersonNameForCompareDropMiddleInitials(a) ===
    normalizePersonNameForCompareDropMiddleInitials(b)
  );
}
