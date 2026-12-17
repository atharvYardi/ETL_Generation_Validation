import { Component, computed, inject, input, output, signal } from '@angular/core';
import { CommonModule } from '@angular/common';
import { FormsModule } from '@angular/forms';
import { REALPAGE_MODULE_SHEET_LAYOUTS } from '../../utils/module-sheet-layouts';
import { arrangeSourceVoyager } from '../../utils/source-voyager-grid.utils';
import {
  buildSheetGrid,
  extractSummary,
  extractTableRegion,
  type GridCell,
  type GridColumn,
  type GridGroup,
  type SheetGrid,
} from '../../utils/sheet-grid.utils';
import { recalcAllModulesAfterEdit } from '../../utils/result-sheet-recalc';
import type { CellValue } from '../../utils/worksheet-adapter';
import { PropertyBatchService } from '../../services/property-batch.service';
import { downloadBlob } from '../../utils/folder-export';
import type { WorkbookRuntime } from '../../services/workbook-runtime';

@Component({
  selector: 'app-module-result-viewer',
  standalone: true,
  imports: [CommonModule, FormsModule],
  templateUrl: './module-result-viewer.component.html',
  styleUrl: './module-result-viewer.component.scss',
})
export class ModuleResultViewerComponent {
  private readonly batch = inject(PropertyBatchService, { optional: true });

  readonly runtime = input.required<WorkbookRuntime | null>();
  readonly moduleId = input.required<string>();
  /** When set (batch mode), summary tables refresh after grid edits. */
  readonly propertyId = input<string | null>(null);
  /** Fired after an editable cell is committed (parent can refresh derived views). */
  readonly gridChanged = output<void>();

  private readonly gridRevision = signal(0);
  /** Index into `grid.columns` for sorting. */
  readonly sortColumnIndex = signal<number | null>(null);
  readonly sortDirection = signal<'asc' | 'desc'>('asc');

  readonly layout = computed(() =>
    REALPAGE_MODULE_SHEET_LAYOUTS.find((l) => l.moduleId === this.moduleId()),
  );

  private readonly sheet = computed(() => {
    const rt = this.runtime();
    const lay = this.layout();
    return rt && lay ? (rt.tryGetSheet(lay.sheetName) ?? null) : null;
  });

  readonly summary = computed(() => {
    this.gridRevision();
    const ws = this.sheet();
    const lay = this.layout();
    if (!ws || !lay?.summaryRows?.length) {
      return [];
    }
    return lay.summaryRows.flatMap((spec) => extractSummary(ws, spec));
  });

  readonly grid = computed(() => {
    this.gridRevision();
    const ws = this.sheet();
    const lay = this.layout();
    // display only: Source | Voyager | Match per field, like the Building sheet
    return ws && lay ? arrangeSourceVoyager(buildSheetGrid(ws, lay), lay.moduleId) : null;
  });

  /** Grid filters (display only; they never change the sheet). */
  readonly searchText = signal('');
  readonly rowFilter = signal<'all' | 'fail' | 'pass'>('all');

  /** How many rows have a failed check / only passed checks (rows without any check cell count in neither). */
  readonly rowCounts = computed(() => {
    const g = this.grid();
    let fail = 0;
    let pass = 0;
    if (g) {
      for (let i = 0; i < g.rows.length; i++) {
        const tone = this.rowTone(g, i);
        if (tone === 'fail') {
          fail++;
        } else if (tone === 'pass') {
          pass++;
        }
      }
    }
    return { all: g?.rows.length ?? 0, fail, pass };
  });

  readonly filtersActive = computed(() => this.rowFilter() !== 'all' || this.searchText().trim() !== '');

  readonly rowOrder = computed(() => {
    const g = this.grid();
    if (!g?.rows.length) {
      return [];
    }
    const filter = this.rowFilter();
    const needle = this.searchText().trim().toLowerCase();
    const indices = g.rows
      .map((_, i) => i)
      .filter((i) => {
        if (filter !== 'all' && this.rowTone(g, i) !== filter) {
          return false;
        }
        return !needle || g.rows[i].some((cell) => (cell?.text ?? '').toLowerCase().includes(needle));
      });
    const sortCi = this.sortColumnIndex();
    if (sortCi == null) {
      return indices;
    }
    const dir = this.sortDirection();
    indices.sort((a, b) => {
      const cmp = this.cellAt(g, a, sortCi).text.localeCompare(this.cellAt(g, b, sortCi).text, undefined, {
        numeric: true,
        sensitivity: 'base',
      });
      return dir === 'asc' ? cmp : -cmp;
    });
    return indices;
  });

  readonly extras = computed(() => {
    this.gridRevision();
    const ws = this.sheet();
    const lay = this.layout();
    if (!ws || !lay?.extras) {
      return [];
    }
    return lay.extras.map((t) => extractTableRegion(ws, t)).filter((t) => t.rows.length > 0);
  });

  /** 'fail' if any check cell of the row failed, 'pass' if it has check cells and all passed, else 'neutral'. */
  private rowTone(grid: SheetGrid, rowIndex: number): 'pass' | 'fail' | 'neutral' {
    let hasPass = false;
    for (let ci = 0; ci < grid.columns.length; ci++) {
      const col = grid.columns[ci];
      if (col.kind === 'spacer') {
        continue;
      }
      const tone = this.matchTone(this.cellAt(grid, rowIndex, ci), col);
      if (tone === 'fail') {
        return 'fail';
      }
      if (tone === 'pass') {
        hasPass = true;
      }
    }
    return hasPass ? 'pass' : 'neutral';
  }

  clearFilters(): void {
    this.searchText.set('');
    this.rowFilter.set('all');
  }

  /** Downloads the rows currently shown (filtered and sorted) as a CSV file. */
  exportCsv(): void {
    const g = this.grid();
    if (!g) {
      return;
    }
    const cols = g.columns.map((col, ci) => ({ col, ci })).filter(({ col }) => col.kind !== 'spacer');
    const quote = (text: string): string => `"${text.replace(/"/g, '""')}"`;
    const lines = [
      cols.map(({ col }) => quote(col.groupLabel ? `${col.groupLabel} - ${col.header}` : col.header)).join(','),
      ...this.rowOrder().map((ri) => cols.map(({ ci }) => quote(this.cellAt(g, ri, ci).text ?? '')).join(',')),
    ];
    // BOM so Excel opens the UTF-8 file correctly
    const blob = new Blob(['\ufeff' + lines.join('\r\n')], { type: 'text/csv;charset=utf-8' });
    const name = (this.layout()?.sheetName ?? this.moduleId()).replace(/[^\w.-]+/g, '_');
    downloadBlob(blob, `${name}_grid.csv`);
  }

  toggleSort(columnIndex: number, col: GridColumn): void {
    if (col.kind === 'spacer') {
      return;
    }
    if (this.sortColumnIndex() === columnIndex) {
      this.sortDirection.update((d) => (d === 'asc' ? 'desc' : 'asc'));
    } else {
      this.sortColumnIndex.set(columnIndex);
      this.sortDirection.set('asc');
    }
  }

  sortIcon(columnIndex: number): string {
    if (this.sortColumnIndex() !== columnIndex) {
      return '↕';
    }
    return this.sortDirection() === 'asc' ? '↑' : '↓';
  }

  cellAt(grid: SheetGrid, rowIndex: number, columnIndex: number): GridCell {
    return grid.rows[rowIndex][columnIndex] ?? { text: '', fill: null };
  }

  isMatchColumn(col: GridColumn): boolean {
    return col.header.trim().toLowerCase() === 'match' || col.role === 'check';
  }

  /** TRUE/FALSE result cells (e.g. Unit, Building ID on the Unit sheet). */
  isBooleanResultCell(col: GridColumn, cell: GridCell): boolean {
    if (col.kind !== 'validation') {
      return false;
    }
    if (this.isMatchColumn(col)) {
      return true;
    }
    const header = col.header.trim().toLowerCase();
    if (header === 'remarks' || header === 'unit code') {
      return false;
    }
    if (col.readOnly) {
      // Derived Pass / Partial / Fail status pill (Rent/Subsidy validation).
      return /^(pass|partial|fail)$/i.test(cell.text.trim());
    }
    if (col.role === 'check') {
      return true;
    }
    const upper = cell.text.trim().toUpperCase();
    if (upper !== 'TRUE' && upper !== 'FALSE' && upper !== 'YES' && upper !== 'NO') {
      return false;
    }
    return col.role === 'id' || col.role === 'plain';
  }

  /** Custom column widths only when a section declares wide (long-text) columns. */
  readonly gridTemplate = computed(() => {
    const g = this.grid();
    if (!g || !g.columns.some((c) => c.wide)) {
      return null;
    }
    return g.columns.map((c) => (c.wide ? 'minmax(340px, 3fr)' : 'minmax(88px, 1fr)')).join(' ');
  });

  isCellEditable(col: GridColumn, cell: GridCell): boolean {
    if (col.kind === 'spacer' || col.colIndex == null || col.readOnly) {
      return false;
    }
    return !this.isBooleanResultCell(col, cell);
  }

  matchTone(cell: GridCell, col: GridColumn): 'pass' | 'fail' | 'neutral' {
    if (!this.isBooleanResultCell(col, cell)) {
      return 'neutral';
    }
    const upper = cell.text.toUpperCase();
    if (upper === 'TRUE' || upper === 'YES' || upper === 'PASS') {
      return 'pass';
    }
    if (upper === 'FALSE' || upper === 'NO' || upper === 'FAIL' || upper === 'PARTIAL') {
      return 'fail';
    }
    if (cell.fill) {
      return 'neutral';
    }
    return 'neutral';
  }

  onFieldEdit(sheetRow: number, col: GridColumn, value: string): void {
    const rt = this.runtime();
    const lay = this.layout();
    if (!rt || !lay || col.colIndex == null) {
      return;
    }
    const cellValue = this.coerceCellValue(value);
    const ws = rt.getSheet(lay.sheetName);
    if (this.isUserCommentColumn(col)) {
      ws.set(sheetRow, col.colIndex, cellValue);
    } else {
      rt.setDataCell(lay.sheetName, sheetRow, col.colIndex, cellValue);
      recalcAllModulesAfterEdit(rt, this.moduleId());
      const propertyId = this.propertyId();
      if (propertyId && this.batch) {
        this.batch.refreshAllJobResultsFromRuntime(propertyId);
      }
    }
    this.gridRevision.update((n) => n + 1);
    this.gridChanged.emit();
  }

  cellTrackKey(sheetRow: number, col: GridColumn, columnIndex: number): string {
    return `${sheetRow}-${col.colIndex ?? columnIndex}`;
  }

  private isUserCommentColumn(col: GridColumn): boolean {
    const header = col.header.trim().toLowerCase();
    return (
      header.includes('comment') ||
      header.includes('remark') ||
      header.includes('note') ||
      header === 'remarks'
    );
  }

  dataRowKey(rowIndex: number): number {
    return this.grid()?.dataRowNumbers[rowIndex] ?? rowIndex;
  }

  /** 1-based grid column start for each group header (same layout as the Excel sheet). */
  groupPlacements(groups: GridGroup[]): { group: GridGroup; startCol: number }[] {
    let start = 1;
    return groups.map((group) => {
      const placement = { group, startCol: start };
      start += group.span;
      return placement;
    });
  }

  extraCellClass(value: string): string {
    return value.trim().startsWith('-') ? 'neg' : '';
  }

  private coerceCellValue(value: string): CellValue {
    const trimmed = value.trim();
    if (trimmed === '') {
      return '';
    }
    if (/^-?\d+(\.\d+)?$/.test(trimmed)) {
      return Number(trimmed);
    }
    return value;
  }
}
