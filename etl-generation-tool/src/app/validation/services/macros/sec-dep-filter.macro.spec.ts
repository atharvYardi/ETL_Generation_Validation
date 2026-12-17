import { describe, expect, it } from 'vitest';
import { secDepLookupVoyagerTCode, secDepNameMatchKeys } from './sec-dep-filter.macro';
import type { CellValue } from '../../utils/worksheet-adapter';

describe('secDepNameMatchKeys (Boston Post)', () => {
  it('links Portillo source Last,First to Voyager First Last with middle initial', () => {
    const src = 'Portillo, Dugal S';
    const voy = 'Dugal S. Portillo (Current)';
    const srcKeys = new Set(secDepNameMatchKeys(src, 'bostonpost'));
    const voyKeys = secDepNameMatchKeys(voy, 'bostonpost');
    expect(voyKeys.some((k) => srcKeys.has(k))).toBe(true);
  });

  it('links Garcia Flores multi-word first name to Voyager order', () => {
    const src = 'Garcia Flores, Maria Del Carmen';
    const voy = 'Maria Del Carmen Garcia Flores (Current)';
    const srcKeys = new Set(secDepNameMatchKeys(src, 'bostonpost'));
    const voyKeys = secDepNameMatchKeys(voy, 'bostonpost');
    expect(voyKeys.some((k) => srcKeys.has(k))).toBe(true);
  });
});

describe('secDepLookupVoyagerTCode', () => {
  it('finds resident code by normalized name and unit', () => {
    const dict = new Map<string, CellValue>();
    for (const nk of secDepNameMatchKeys('Dugal S. Portillo (Current)', 'bostonpost')) {
      dict.set(`${nk}|6`, 't0818998');
    }
    const code = secDepLookupVoyagerTCode(
      dict,
      'Portillo, Dugal S',
      '6',
      'bostonpost',
      (u) => String(parseInt(u, 10)),
    );
    expect(code).toBe('t0818998');
  });
});
