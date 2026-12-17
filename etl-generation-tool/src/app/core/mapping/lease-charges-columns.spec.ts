import { describe, expect, it } from 'vitest';
import { REALPAGE_MAPPING_SETS } from '../etl/realpage/realpage-mapping';
import { MAPPING_SETS, targetOptions } from './mapping.models';
import { validateMapping } from './mapping-validator';

describe('Lease Charges column mapping', () => {
  for (const [name, sets] of [['MRI Boston Post', MAPPING_SETS], ['RealPage', REALPAGE_MAPPING_SETS]] as const) {
    it(`${name}: set exists, targets are ETL_ResLeaseCharges columns and the defaults are valid`, () => {
      const set = sets.find((s) => s.id === 'lease-charges-columns')!;
      expect(set).toBeTruthy();
      expect(set.title).toBe('Lease Charges columns');
      const options = targetOptions(set);
      expect(options).toContain('Charge_Code');
      expect(set.defaults.every((d) => options.includes(d.target))).toBe(true);
      expect(validateMapping(set, set.defaults)).toEqual([]);
    });

    it(`${name}: validation flags an unknown Voyager field and a field mapped twice`, () => {
      const set = sets.find((s) => s.id === 'lease-charges-columns')!;
      const kinds = validateMapping(set, [
        { source: 'Rent', target: 'Amount', flags: {} },
        { source: 'Other', target: 'Amount', flags: {} },
        { source: 'X', target: 'Not_A_Column', flags: {} },
      ]).map((i) => i.kind);
      expect(kinds).toContain('duplicate');
      expect(kinds).toContain('unknown-target');
    });

    it(`${name}: the existing Lease charge settings set is unchanged`, () => {
      const s = sets.find((x) => x.id === 'lease-charges')!;
      expect(s.title).toBe('Lease charge settings');
      expect(s.unique).toBe('source');
    });
  }
});
