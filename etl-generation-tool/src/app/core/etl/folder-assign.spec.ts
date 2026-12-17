import { describe, expect, it } from 'vitest';
import { FOLDER_SELECT_MODULES } from './folder-assign';

describe('Select folder', () => {
  it('is offered by exactly the five Resident / Financial modules', () => {
    expect([...FOLDER_SELECT_MODULES].sort()).toEqual(['charges-prepayments', 'lease-charges', 'resident', 'roommate', 'security-deposit']);
  });
});
