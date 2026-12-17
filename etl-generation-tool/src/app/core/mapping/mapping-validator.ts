import { MappingRow, MappingSetDef, targetOptions } from './mapping.models';

export interface MappingIssue {
  setId: string;
  /** Row index in the set (0-based), -1 for set-level issues. */
  rowIndex: number;
  kind: 'required' | 'duplicate' | 'unknown-target' | 'missing';
  message: string;
}

const norm = (s: string) => s.trim().toLowerCase();

/** Required-field, missing-mapping, duplicate-mapping and unknown-target checks for one mapping set. */
export function validateMapping(set: MappingSetDef, rows: MappingRow[]): MappingIssue[] {
  const issues: MappingIssue[] = [];
  const add = (rowIndex: number, kind: MappingIssue['kind'], message: string) => issues.push({ setId: set.id, rowIndex, kind, message });
  const options = new Set(targetOptions(set).map(norm));

  const seen = new Map<string, number>();
  rows.forEach((r, i) => {
    const src = norm(r.source);
    const tgt = norm(r.target);
    if (src === '' && tgt === '') return;

    if (set.unique === 'source') {
      if (src === '') add(i, 'missing', `${set.sourceLabel} is blank.`);
    } else if (tgt === '') {
      add(i, 'missing', `"${r.source}" is not mapped to a ${set.targetLabel}.`);
    }

    if (set.etlSheet && tgt !== '' && options.size > 0 && !options.has(tgt)) {
      add(i, 'unknown-target', `"${r.target}" is not a column of ${set.etlSheet}.`);
    }

    const key = set.unique === 'target' ? tgt : src;
    if (key !== '') {
      const first = seen.get(key);
      if (first !== undefined) {
        add(i, 'duplicate', `Duplicate ${set.unique === 'target' ? set.targetLabel : set.sourceLabel} "${set.unique === 'target' ? r.target : r.source}" (also row ${first + 1}).`);
      } else seen.set(key, i);
    }
  });

  for (const req of set.requiredTargets) {
    const hit = rows.find((r) => norm(r.target) === norm(req));
    const hasSource = hit && norm(hit.source) !== '';
    if (!hit || !hasSource) add(-1, 'required', `Required ${set.targetLabel} "${req}" is not mapped to a source column.`);
  }
  return issues;
}
