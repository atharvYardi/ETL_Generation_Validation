import type { ModuleState } from '../core/services/etl-state.service';

export type ModuleNavDot = 'idle' | 'pass' | 'error' | 'warning';

/** Maps stored module run state to the sidebar status disc. */
export function moduleNavDotForTest(s: ModuleState | undefined): ModuleNavDot {
  return moduleNavDot(s);
}

export function moduleNavDot(s: ModuleState | undefined): ModuleNavDot {
  if (!s) return 'idle';
  if (s.status === 'error' || (s.error && !s.result)) return 'error';
  if (s.result || s.status === 'done') {
    const issues = s.result?.issues.length ?? 0;
    return issues > 0 ? 'warning' : 'pass';
  }
  return 'idle';
}

export const NAV_DOT_TITLE: Record<ModuleNavDot, string> = {
  idle: 'Not generated yet',
  pass: 'Generated, no errors',
  warning: 'Generated with errors',
  error: 'Run failed',
};