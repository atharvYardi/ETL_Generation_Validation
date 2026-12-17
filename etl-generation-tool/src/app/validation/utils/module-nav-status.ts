export type ModuleNavStatusTone = 'missing' | 'partial' | 'ready' | 'validated';

export function moduleNavStatus(
  filesReady: number,
  filesRequired: number,
  validated: boolean,
): { label: string; tone: ModuleNavStatusTone } {
  if (filesRequired === 0) {
    return validated
      ? { label: 'Validated', tone: 'validated' }
      : { label: 'Ready to validate', tone: 'ready' };
  }
  if (validated) {
    return { label: 'Validated', tone: 'validated' };
  }
  if (filesReady === 0) {
    return { label: 'Missing file', tone: 'missing' };
  }
  if (filesReady < filesRequired) {
    return { label: 'File selected', tone: 'partial' };
  }
  return { label: 'Ready to validate', tone: 'ready' };
}
