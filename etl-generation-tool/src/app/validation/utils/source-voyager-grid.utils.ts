import { colLetterToIndex } from './excel-common';
import type { GridCell, GridColumn, GridGroup, SheetGrid } from './sheet-grid.utils';

/**
 * Display only. Most result sheets keep three blocks side by side (Validation | Source Data | Voyager Data).
 * This puts every field into one group in the same order as the Building sheet:
 *
 *   [ Field name ]  Source | Voyager | Match
 *
 * Columns keep their worksheet column (`colIndex`), so editing, recalculation and export work exactly as before.
 */

interface FieldDef {
  label: string;
  /** Column letters of the worksheet. */
  source?: string;
  voyager?: string;
  match?: string;
}

interface SingleDef {
  col: string;
  /** Replaces the sheet header (display only). */
  header?: string;
}

interface ArrangeDef {
  fields: FieldDef[];
  /** Total / overall result columns and remark columns, shown after the fields. */
  singles: SingleDef[];
  /** Columns from this letter on (e.g. Rent & Subsidy) stay exactly as they were. */
  keepFrom?: string;
}

const ARRANGE_DEFS: Record<string, ArrangeDef> = {
  'unit-type': {
    fields: [
      { label: 'Property', source: 'I', voyager: 'P', match: 'A' },
      { label: 'Unit Type', source: 'J', voyager: 'Q', match: 'B' },
      { label: 'Description', source: 'K', voyager: 'R', match: 'C' },
      { label: 'Sqft', source: 'L', voyager: 'S', match: 'D' },
      { label: 'Rooms', source: 'M', voyager: 'T', match: 'E' },
      { label: 'Bath', source: 'N', voyager: 'U', match: 'F' },
    ],
    singles: [{ col: 'G' }],
  },
  unit: {
    fields: [
      { label: 'Unit', source: 'M', voyager: 'V', match: 'B' },
      { label: 'Building ID', source: 'N', voyager: 'W', match: 'C' },
      { label: 'Address', source: 'O', voyager: 'X', match: 'D' },
      { label: 'Unit Type', source: 'P', voyager: 'Y', match: 'E' },
      { label: 'Rent', source: 'Q', voyager: 'Z', match: 'F' },
      { label: 'Sqft', source: 'R', voyager: 'AA', match: 'G' },
      { label: 'Room', source: 'S', voyager: 'AB', match: 'H' },
      { label: 'Bath', source: 'T', voyager: 'AC', match: 'I' },
    ],
    singles: [{ col: 'J' }, { col: 'K' }],
  },
  resident: {
    fields: [
      { label: 'Unit Number', source: 'K', voyager: 'S', match: 'A' },
      { label: 'Tenant Name', source: 'L', voyager: 'T', match: 'B' },
      { label: 'Move In Date', source: 'M', voyager: 'U', match: 'C' },
      { label: 'Phone Number (Office)', source: 'N', voyager: 'V', match: 'D' },
      { label: 'Phone Number (Home)', source: 'O', voyager: 'W', match: 'E' },
      { label: 'Phone Number (Mobile)', source: 'P', voyager: 'X', match: 'F' },
      { label: 'Email', source: 'Q', voyager: 'Y', match: 'G' },
    ],
    singles: [{ col: 'H' }, { col: 'I' }],
  },
  roommate: {
    fields: [
      { label: 'Unit Number', source: 'H', voyager: 'N', match: 'B' },
      { label: 'Head of Household Name', source: 'I', voyager: 'O', match: 'C' },
      { label: 'Roommate Name', source: 'J', voyager: 'P', match: 'D' },
      { label: 'Key Data', source: 'A', voyager: 'M' },
    ],
    singles: [{ col: 'F' }],
  },
  'lease-charges': {
    fields: [
      { label: 'Unit', source: 'I', voyager: 'N', match: 'B' },
      { label: 'Resident Name', source: 'J', voyager: 'O', match: 'C' },
      { label: 'Charge Code', source: 'K', voyager: 'P', match: 'D' },
      { label: 'Amount', source: 'L', voyager: 'Q', match: 'E' },
    ],
    singles: [{ col: 'F' }, { col: 'G' }],
    keepFrom: 'AB',
  },
  'security-deposit': {
    fields: [
      { label: 'Unit', source: 'H', voyager: 'M', match: 'C' },
      { label: 'Resident Code', source: 'K', voyager: 'N' },
      // the Voyager name column of the validation block is the name looked up by that code
      { label: 'Resident Name', source: 'I', voyager: 'B', match: 'D' },
      { label: 'Deposit On Hand', source: 'J', voyager: 'P', match: 'E' },
    ],
    singles: [{ col: 'F' }],
  },
  'charge-prepay': {
    fields: [
      { label: 'Unit', source: 'H', voyager: 'M' },
      { label: 'Tenant Name', source: 'I', voyager: 'N', match: 'C' },
      { label: 'Charge Code', source: 'J', voyager: 'P', match: 'D' },
      { label: 'Amount', source: 'K', voyager: 'Q', match: 'E' },
      { label: 'Tenant Code', voyager: 'O' },
    ],
    singles: [{ col: 'F' }, { col: 'R', header: 'Voyager Remark' }],
  },
};

/** Modules whose Results grid and Excel export use Source | Voyager | Match per field. */
export function usesArrangedResultGrid(moduleId: string): boolean {
  return moduleId in ARRANGE_DEFS;
}

/** Returns the grid with Source, Voyager and Match side by side per field (other modules are returned unchanged). */
export function arrangeSourceVoyager(grid: SheetGrid, moduleId: string): SheetGrid {
  const def = ARRANGE_DEFS[moduleId];
  if (!def) {
    return grid;
  }

  // position of every worksheet column in the original grid
  const posByCol = new Map<number, number>();
  grid.columns.forEach((col, pos) => {
    if (col.colIndex != null) {
      posByCol.set(col.colIndex, pos);
    }
  });
  const positionOf = (letter: string | undefined): number | null =>
    letter ? (posByCol.get(colLetterToIndex(letter)) ?? null) : null;

  const columns: GridColumn[] = [];
  const groups: GridGroup[] = [];
  const order: number[] = [];

  const push = (pos: number, col: GridColumn): void => {
    columns.push(col);
    order.push(pos);
  };

  for (const field of def.fields) {
    const parts: { pos: number; header: string; role: 'plain' | 'check' }[] = [];
    const s = positionOf(field.source);
    const v = positionOf(field.voyager);
    const m = positionOf(field.match);
    if (s != null) {
      parts.push({ pos: s, header: 'Source', role: 'plain' });
    }
    if (v != null) {
      parts.push({ pos: v, header: 'Voyager', role: 'plain' });
    }
    if (m != null) {
      parts.push({ pos: m, header: 'Match', role: 'check' });
    }
    if (parts.length === 0) {
      continue;
    }
    for (const part of parts) {
      push(part.pos, { ...grid.columns[part.pos], header: part.header, role: part.role, groupLabel: field.label });
    }
    groups.push({ label: field.label, span: parts.length, kind: 'validation' });
  }

  for (const single of def.singles) {
    const pos = positionOf(single.col);
    if (pos == null) {
      continue;
    }
    const original = grid.columns[pos];
    const header = single.header ?? original.header;
    const isResult = !/remark|comment|note/i.test(header);
    push(pos, {
      ...original,
      header,
      role: isResult ? 'check' : 'plain',
      groupLabel: '',
    });
    groups.push({ label: '', span: 1, kind: 'validation' });
  }

  // columns that stay as they were (with their own group headers)
  if (def.keepFrom) {
    const first = positionOf(def.keepFrom);
    if (first != null) {
      const start = first > 0 && grid.columns[first - 1].kind === 'spacer' ? first - 1 : first;
      const groupAt: GridGroup[] = [];
      for (const g of grid.groups) {
        for (let i = 0; i < g.span; i++) {
          groupAt.push(g);
        }
      }
      const keptStart = groups.length;
      for (let pos = start; pos < grid.columns.length; pos++) {
        push(pos, grid.columns[pos]);
        const g = groupAt[pos];
        const last = groups[groups.length - 1];
        if (last && g && groups.length > keptStart && last.kind === g.kind && last.label === g.label) {
          last.span += 1;
        } else if (g) {
          groups.push({ label: g.label, span: 1, kind: g.kind });
        }
      }
    }
  }

  const rows: GridCell[][] = grid.rows.map((row) => order.map((pos) => row[pos] ?? { text: '', fill: null }));
  return { ...grid, groups, columns, rows };
}
