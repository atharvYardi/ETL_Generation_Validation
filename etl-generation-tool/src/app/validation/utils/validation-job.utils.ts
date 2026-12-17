import type { ModuleRunStatus, ModuleValidationResult, ValidationJobStatus } from '../models/property-batch.models';

export function jobKey(propertyId: string, moduleId: string): string {
  return `${propertyId}::${moduleId}`;
}

export function parseJobKey(key: string): { propertyId: string; moduleId: string } {
  const idx = key.indexOf('::');
  return { propertyId: key.slice(0, idx), moduleId: key.slice(idx + 2) };
}

export function runStatusToJobStatus(status: ModuleRunStatus): ValidationJobStatus {
  switch (status) {
    case 'pass':
      return 'PASSED';
    case 'warning':
      return 'WARNING';
    case 'error':
      return 'FAILED';
    case 'blocked':
      return 'BLOCKED';
    case 'running':
      return 'RUNNING';
    case 'skipped':
      return 'NOT_SELECTED';
    default:
      return 'NOT_RUN';
  }
}

export function aggregatePropertyStatus(modules: ModuleValidationResult[]): ModuleRunStatus {
  const ran = modules.filter((m) => m.status !== 'not_run' && m.status !== 'skipped');
  if (ran.length === 0) {
    return 'not_run';
  }
  if (ran.some((m) => m.status === 'error' || m.status === 'blocked')) {
    return 'error';
  }
  if (ran.some((m) => m.status === 'warning')) {
    return 'warning';
  }
  if (ran.every((m) => m.status === 'pass')) {
    return 'pass';
  }
  return 'not_run';
}
