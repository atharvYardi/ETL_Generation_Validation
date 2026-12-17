import { ChangeDetectionStrategy, Component, computed, inject, signal } from '@angular/core';
import { CdkVirtualScrollViewport, CdkFixedSizeVirtualScroll, CdkVirtualForOf } from '@angular/cdk/scrolling';
import { EtlStateService } from '../../core/services/etl-state.service';
import { ExportService } from '../../core/services/export.service';
/** Equivalent of the workbook's Error_Tracking tab: Sheet, Column, Row, Error message (virtual scrolled). */
@Component({
  selector: 'etl-error-tracking',
  imports: [CdkVirtualScrollViewport, CdkFixedSizeVirtualScroll, CdkVirtualForOf],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `
    <div class="page">
      <header class="page-header">
        <div>
          <h1>Error Tracking</h1>
        </div>
        <div class="row-actions">
          <button type="button" class="btn btn-primary" [disabled]="errors().length === 0" (click)="exporter.exportErrorReport()">Export to Excel</button>
        </div>
      </header>

      <section class="card-surface card-pad">
        <div class="filters">
          <select class="form-control filter" [value]="sheet()" (change)="sheet.set($any($event.target).value)" aria-label="Filter by sheet">
            <option value="">All sheets ({{ errors().length }})</option>
            @for (s of sheets(); track s.name) {
              <option [value]="s.name">{{ s.name }} ({{ s.count }})</option>
            }
          </select>
          <input class="form-control filter" type="search" placeholder="Search message or column" [value]="query()" (input)="query.set($any($event.target).value)" aria-label="Search message or column" />
          <span class="muted">{{ filtered().length }} shown</span>
        </div>

        <div class="eg">
          <div class="eg-head">
            <div class="c-sheet">Sheet</div><div class="c-col">Column</div><div class="c-row">Row</div><div class="c-msg">Error Message</div>
          </div>
          <cdk-virtual-scroll-viewport itemSize="34" class="eg-vp">
            <div *cdkVirtualFor="let e of filtered(); trackBy: trackByIndex" class="eg-row">
              <div class="c-sheet">{{ e.sheet }}</div>
              <div class="c-col">{{ e.column }}</div>
              <div class="c-row">{{ e.row || '' }}</div>
              <div class="c-msg" [title]="e.message">{{ e.message }}</div>
            </div>
          </cdk-virtual-scroll-viewport>
          @if (filtered().length === 0) {
            <p class="empty muted">{{ errors().length === 0 ? 'No errors. Generate an ETL to see its validation results here.' : 'No errors match the filter.' }}</p>
          }
        </div>
      </section>
    </div>
  `,
  styles: `
    .filters { display: flex; flex-wrap: wrap; gap: 0.6rem; align-items: center; margin-bottom: 0.8rem; }
    .filter { max-width: 280px; }
    .eg { position: relative; border: 1px solid var(--border-color); border-radius: var(--radius-control); overflow: hidden; }
    .eg-vp { height: 480px; scrollbar-gutter: stable; }
    .eg-head, .eg-row { display: flex; align-items: center; }
    /* same gutter as the viewport so header columns line up with the rows when the scrollbar shows */
    .eg-head { position: relative; z-index: 1; overflow: hidden; scrollbar-gutter: stable; background: #fff; font-weight: var(--font-weight-bold); color: var(--body-color); border-bottom: 2px solid var(--border-subtle); box-shadow: 0 2px 2px -1px rgba(0, 0, 0, 0.4); }
    .eg-head > div, .eg-row > div { padding: 0 0.7rem; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
    .eg-head > div { height: 34px; line-height: 34px; font-size: 13px; }
    /* row height must equal itemSize (34) including the border, or virtual scrolling drifts */
    .eg-row { height: 34px; box-sizing: border-box; border-bottom: 1px solid var(--border-subtle); }
    .eg-row > div { height: 33px; line-height: 33px; font-size: var(--font-size-body); }
    .eg-row:hover { background: var(--row-highlight); }
    .c-sheet { flex: 0 0 200px; }
    .c-col { flex: 0 0 230px; }
    .c-row { flex: 0 0 70px; text-align: right; font-variant-numeric: tabular-nums; }
    .c-msg { flex: 1 1 auto; min-width: 200px; }
    .empty { position: absolute; top: 36px; left: 0; right: 0; bottom: 0; margin: 0; display: flex; align-items: center; justify-content: center; padding: 1.2rem; text-align: center; pointer-events: none; }
  `,
})
export class ErrorTrackingComponent {
  private readonly state = inject(EtlStateService);
  protected readonly exporter = inject(ExportService);
  protected readonly errors = this.state.allErrors;
  protected readonly sheet = signal('');
  protected readonly query = signal('');

  protected readonly sheets = computed(() => {
    const counts = new Map<string, number>();
    for (const e of this.errors()) counts.set(e.sheet, (counts.get(e.sheet) ?? 0) + 1);
    return [...counts].map(([name, count]) => ({ name, count }));
  });

  protected readonly filtered = computed(() => {
    const s = this.sheet();
    const q = this.query().trim().toLowerCase();
    return this.errors().filter((e) => (!s || e.sheet === s) && (!q || e.message.toLowerCase().includes(q) || e.column.toLowerCase().includes(q)));
  });

  protected trackByIndex = (i: number) => i;
}
