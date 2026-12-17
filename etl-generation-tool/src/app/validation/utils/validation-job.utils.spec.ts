import { describe, expect, it } from 'vitest';
import { aggregatePropertyStatus, jobKey, runStatusToJobStatus } from './validation-job.utils';
import type { ModuleValidationResult } from '../models/property-batch.models';

describe('validation-job.utils', () => {
  it('jobKey is stable', () => {
    expect(jobKey('p1', 'resident')).toBe('p1::resident');
  });

  it('runStatusToJobStatus maps pass to PASSED', () => {
    expect(runStatusToJobStatus('pass')).toBe('PASSED');
  });

  it('aggregatePropertyStatus ignores not_run modules', () => {
    const modules: ModuleValidationResult[] = [
      { moduleId: 'a', moduleLabel: 'A', status: 'pass', messages: [], passedChecks: 1, warningChecks: 0, errorChecks: 0, durationMs: 0 },
      { moduleId: 'b', moduleLabel: 'B', status: 'not_run', messages: [], passedChecks: 0, warningChecks: 0, errorChecks: 0, durationMs: 0 },
    ];
    expect(aggregatePropertyStatus(modules)).toBe('pass');
  });
});
