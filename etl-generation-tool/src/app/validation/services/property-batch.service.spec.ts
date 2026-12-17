import { describe, expect, it } from 'vitest';
import { getFileSlotsForModules } from './module-slot.registry';

describe('Property batch file slots', () => {
  it('unit module requires source and voyager files', () => {
    const slots = getFileSlotsForModules(['unit']);
    const required = slots.filter((s) => s.required);
    expect(required.length).toBeGreaterThanOrEqual(2);
    expect(required.some((s) => s.kind === 'file')).toBe(true);
  });

  it('property module includes matrix folder slot', () => {
    const slots = getFileSlotsForModules(['property']);
    expect(slots.some((s) => s.kind === 'folder' && s.label.includes('Matrix'))).toBe(true);
    expect(slots.some((s) => s.label.includes('Property Report'))).toBe(true);
  });
});
