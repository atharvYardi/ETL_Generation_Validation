import { describe, expect, it } from 'vitest';
import { moduleNavStatus } from './module-nav-status';

describe('moduleNavStatus', () => {
  it('returns missing when no files', () => {
    expect(moduleNavStatus(0, 2, false)).toEqual({ label: 'Missing file', tone: 'missing' });
  });

  it('returns partial when some files', () => {
    expect(moduleNavStatus(1, 2, false)).toEqual({ label: 'File selected', tone: 'partial' });
  });

  it('returns validated when data exists', () => {
    expect(moduleNavStatus(2, 2, true)).toEqual({ label: 'Validated', tone: 'validated' });
  });
});
