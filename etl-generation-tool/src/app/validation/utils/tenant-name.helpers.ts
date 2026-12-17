import { cleanTrim, worksheetTrim } from './excel-common';
import {
  normalizePersonNameForCompare,
  normalizePersonNameForCompareDropMiddleInitials,
  personNamesMatch,
} from './person-name.helpers';

export {
  personNamesMatch,
  normalizePersonNameForCompare,
  normalizePersonNameForCompareDropMiddleInitials,
} from './person-name.helpers';

export function normalizeUnitKey(unitVal: string): string {
  return cleanTrim(unitVal.replace(/\t/g, '')).toUpperCase();
}

/** Boston Post rent roll (5) vs Voyager (05) — same apt for match/sort. */
export function normalizeBostonPostUnitKey(unitVal: unknown): string {
  let s = cleanTrim(String(unitVal ?? '').replace(/\t/g, ''));
  if (s === '') {
    return '';
  }
  if (/^\d+\.0+$/.test(s)) {
    s = String(parseInt(s, 10));
  }
  if (/^\d+$/.test(s)) {
    return String(parseInt(s, 10));
  }
  return s.toUpperCase();
}

export function compareBostonPostUnitsForSort(a: unknown, b: unknown): number {
  const na = normalizeBostonPostUnitKey(a);
  const nb = normalizeBostonPostUnitKey(b);
  return na.localeCompare(nb, undefined, { numeric: true, sensitivity: 'base' });
}

/** Boston Post Resident.bas NormalizeTenantName — order preserved, not sorted. */
export function normalizeTenantNameBostonPost(fullName: string): string {
  let cleaned = worksheetTrim(String(fullName).replace(/,/g, '')).toUpperCase();
  if (cleaned === '') {
    return '';
  }
  const parts = cleaned.split(/\s+/).filter((p) => p.length > 1);
  return parts.join(' ');
}

/** Dictionary / lookup key for tenant-resident name matching (compare-only; not for display). */
export function bostonPostTenantMatchKey(fullName: string): string {
  return normalizePersonNameForCompareDropMiddleInitials(fullName);
}

export function bostonPostTenantsMatch(a: unknown, b: unknown): boolean {
  return personNamesMatch(a, b);
}

export function tenantMatchKey(fullName: string): string {
  return normalizePersonNameForCompare(fullName);
}

export function sortTenantNameForDisplay(fullName: unknown): string {
  let s = cleanTrim(fullName);
  if (s === '') {
    return '';
  }
  if (!s.includes(',')) {
    return s;
  }
  const parts = s.split(',');
  const lastName = cleanTrim(parts[0]);
  const firstParts = cleanTrim(parts.slice(1).join(',')).split(' ');
  const kept = firstParts.filter((p) => p.length > 1);
  return cleanTrim(`${kept.join(' ')} ${lastName}`);
}

export function normalizeTenantNameRR(fullName: unknown): string {
  let s = cleanTrim(fullName);
  if (s === '') {
    return '';
  }
  let firstName = '';
  let lastName = '';
  if (s.includes(',')) {
    const parts = s.split(',');
    lastName = cleanTrim(parts[0]);
    firstName = cleanTrim(parts.slice(1).join(','));
  } else {
    const parts = s.split(' ');
    if (parts.length === 1) {
      return parts[0].toUpperCase();
    }
    lastName = parts[parts.length - 1];
    firstName = parts[0];
    let middleName = '';
    for (let i = 1; i < parts.length - 1; i++) {
      if (parts[i].length > 1) {
        middleName += `${parts[i]} `;
      }
    }
    firstName = cleanTrim(`${firstName} ${middleName}`);
  }
  const firstParts = firstName.split(' ').filter((p) => p.length > 1);
  return cleanTrim(`${firstParts.map((p) => p.toUpperCase()).join(' ')} ${lastName.toUpperCase()}`);
}

export function parsePhoneByPrefix(
  phoneRaw: string,
): { office: string; home: string; mobile: string } {
  const cleaned = cleanTrim(phoneRaw);
  if (cleaned === '') {
    return { office: '', home: '', mobile: '' };
  }
  const prefix = cleaned.slice(0, 2).toUpperCase();
  const rest = cleanTrim(cleaned.slice(2));
  switch (prefix) {
    case 'W:':
      return { office: rest, home: '', mobile: '' };
    case 'H:':
      return { office: '', home: rest, mobile: '' };
    case 'C:':
      return { office: '', home: '', mobile: rest };
    default:
      return { office: '', home: cleaned, mobile: '' };
  }
}
