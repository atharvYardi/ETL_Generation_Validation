import { Injectable, computed, inject, signal } from '@angular/core';
import {
  LayoutMapping,
  MatrixField,
  MatrixProgram,
  ProgramRule,
  alternatives,
  emptyLayout,
  hasMappings,
  layoutToSheets,
  parseLayoutMapping,
} from '../etl/layout-mapping';
import { SourceBook } from '../etl/source-book';
import { ExportService } from '../services/export.service';
import { ToastService } from '../services/toast.service';

/** One client's way of naming things: a named layout. */
export interface LayoutProfile {
  name: string;
  layout: LayoutMapping;
}

interface Stored {
  version: 1;
  active: string;
  profiles: LayoutProfile[];
}

const STORAGE_KEY = 'etl-generation-tool.layouts.v1';

const clone = (l: LayoutMapping): LayoutMapping => ({
  matrix: {
    code: [...l.matrix.code], name: [...l.matrix.name], address: [...l.matrix.address],
    city: [...l.matrix.city], state: [...l.matrix.state], zip: [...l.matrix.zip],
  },
  matrixPrograms: l.matrixPrograms.map((p) => ({ ...p })),
  compliance: l.compliance.map((r) => ({ ...r })),
});

/**
 * Client layouts (Tools > Layout Mapping): per client, the headers of the Property Matrix and the program sheets of the
 * Compliance Workbook. The active layout goes with every run; "none" = the standard rules (the macros' own header names).
 */
@Injectable({ providedIn: 'root' })
export class LayoutService {
  private readonly exporter = inject(ExportService);
  private readonly toast = inject(ToastService);

  private readonly initial = this.load();
  readonly profiles = signal<LayoutProfile[]>(this.initial.profiles);
  /** Name of the layout in use; '' = none (standard rules). */
  readonly activeName = signal(this.initial.active);
  readonly dirty = signal(false);

  readonly active = computed(() => this.profiles().find((p) => p.name === this.activeName()) ?? null);
  /** Layout sent with a run: null when none is chosen or it maps nothing. */
  readonly activeLayout = computed<LayoutMapping | null>(() => {
    const p = this.active();
    return p && hasMappings(p.layout) ? p.layout : null;
  });

  private load(): Stored {
    try {
      const raw = typeof localStorage !== 'undefined' ? localStorage.getItem(STORAGE_KEY) : null;
      if (raw) {
        const s = JSON.parse(raw) as Stored;
        if (Array.isArray(s.profiles) && s.profiles.length > 0) {
          const profiles = s.profiles.map((p) => ({ name: String(p.name), layout: { ...emptyLayout(), ...p.layout, matrix: { ...emptyLayout().matrix, ...p.layout?.matrix } } }));
          return { version: 1, active: profiles.some((p) => p.name === s.active) ? s.active : '', profiles };
        }
      }
    } catch {
      /* ignore */
    }
    // First use: one empty layout is ready to fill in. An empty layout maps nothing, so runs still use the standard rules.
    return { version: 1, active: 'My layout', profiles: [{ name: 'My layout', layout: emptyLayout() }] };
  }

  private edit(change: (l: LayoutMapping) => void): void {
    const name = this.activeName();
    this.profiles.update((all) =>
      all.map((p) => {
        if (p.name !== name) return p;
        const layout = clone(p.layout);
        change(layout);
        return { ...p, layout };
      }),
    );
    this.dirty.set(true);
  }

  // ------------------------------------------------------------------ profiles

  select(name: string): void {
    this.activeName.set(this.profiles().some((p) => p.name === name) ? name : '');
    this.dirty.set(true);
  }

  /** Adds a layout and makes it the active one. `layout` pre-fills it (detected / imported). */
  create(name: string, layout: LayoutMapping = emptyLayout()): boolean {
    let n = name.trim();
    if (n === '') {
      // no name typed: "Layout 2", "Layout 3" ...
      let i = this.profiles().length + 1;
      while (this.profiles().some((p) => p.name === `Layout ${i}`)) i++;
      n = `Layout ${i}`;
    }
    if (this.profiles().some((p) => p.name.toLowerCase() === n.toLowerCase())) {
      this.toast.warning(`A layout named "${n}" already exists.`);
      return false;
    }
    this.profiles.update((all) => [...all, { name: n, layout: clone(layout) }]);
    this.activeName.set(n);
    this.dirty.set(true);
    return true;
  }

  removeActive(): void {
    const name = this.activeName();
    this.profiles.update((all) => all.filter((p) => p.name !== name));
    this.activeName.set('');
    this.dirty.set(true);
  }

  // ------------------------------------------------------------------ editing the active layout

  /** `text`: one or more headers separated by | */
  setMatrixField(field: MatrixField, text: string): void {
    this.edit((l) => (l.matrix[field] = alternatives(text)));
  }

  addProgram(): void {
    this.edit((l) => l.matrixPrograms.push({ header: '', projectType: '' }));
  }
  updateProgram(i: number, patch: Partial<MatrixProgram>): void {
    this.edit((l) => (l.matrixPrograms[i] = { ...l.matrixPrograms[i], ...patch }));
  }
  removeProgram(i: number): void {
    this.edit((l) => l.matrixPrograms.splice(i, 1));
  }

  addRule(): void {
    this.edit((l) => l.compliance.push({ sheet: '', column: '', projectType: 'A' }));
  }
  updateRule(i: number, patch: Partial<ProgramRule>): void {
    this.edit((l) => (l.compliance[i] = { ...l.compliance[i], ...patch }));
  }
  removeRule(i: number): void {
    this.edit((l) => l.compliance.splice(i, 1));
  }

  /** Replaces the active layout's content (auto-detect, import). */
  replace(layout: LayoutMapping): void {
    this.edit((l) => Object.assign(l, clone(layout)));
  }

  /** Rows with a missing header / sheet name, for the page's warnings. */
  readonly issues = computed<string[]>(() => {
    const l = this.active()?.layout;
    if (!l) return [];
    const out: string[] = [];
    l.matrixPrograms.forEach((p, i) => p.header.trim() === '' && out.push(`Matrix Programs row ${i + 1}: enter the matrix header.`));
    l.compliance.forEach((r, i) => r.sheet.trim() === '' && out.push(`Compliance Programs row ${i + 1}: enter the compliance sheet name.`));
    return out;
  });

  // ------------------------------------------------------------------ persistence, Excel

  save(): void {
    try {
      const data: Stored = { version: 1, active: this.activeName(), profiles: this.profiles() };
      localStorage.setItem(STORAGE_KEY, JSON.stringify(data));
      this.dirty.set(false);
      this.toast.success('Layout Mapping saved.');
    } catch {
      this.toast.error('Could not save the Layout Mapping in this browser.');
    }
  }

  async exportExcel(): Promise<void> {
    const p = this.active();
    if (!p) return;
    await this.exporter.exportSheets(`Layout_Mapping_${p.name.replace(/[^\w.-]+/g, '_')}.xlsx`, layoutToSheets(p.layout));
  }

  /** Reads an exported mapping sheet into the active layout (or a new layout named after the file when none is active). */
  async importFile(file: File): Promise<void> {
    try {
      const { layout, problems } = parseLayoutMapping(SourceBook.fromBuffer(file.name, await file.arrayBuffer(), 'all'));
      if (!this.active()) {
        if (!this.create(file.name.replace(/\.[^.]+$/, ''), layout)) return;
      } else this.replace(layout);
      if (problems.length > 0) this.toast.warning(`Imported with ${problems.length} problem(s): ${problems[0]}`);
      else this.toast.success(`Imported ${file.name}.`);
    } catch (e) {
      this.toast.error(`Could not import: ${e instanceof Error ? e.message : e}`);
    }
  }
}
