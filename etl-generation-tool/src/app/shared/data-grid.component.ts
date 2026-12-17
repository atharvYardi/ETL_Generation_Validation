import {
  AfterViewInit,
  ChangeDetectionStrategy,
  Component,
  ElementRef,
  OnDestroy,
  computed,
  effect,
  inject,
  input,
  output,
  signal,
  viewChild,
} from '@angular/core';
import { CdkVirtualScrollViewport, CdkFixedSizeVirtualScroll, CdkVirtualForOf } from '@angular/cdk/scrolling';
import { CellValue } from '../core/models/etl.models';
import { cleanNumber, formatMdy, parseVbaDateString } from '../core/etl/excel-dates';
import { CellEdit, parseCellText } from '../core/validation/edit-cell';

const DASH_DATE = /^(?:\d{4}-\d{1,2}-\d{1,2}|\d{1,2}-\d{1,2}-\d{4})$/;
const ROW_NUM_WIDTH = 56;

/**
 * Reusable read-only grid with row virtualisation (only visible rows are in the DOM), so 100k+ rows stay smooth.
 * `rowNumbers` are the worksheet row numbers shown in the gutter; `errorCells` holds "<row>|<header lower-case>" keys to highlight.
 */
@Component({
  selector: 'etl-data-grid',
  imports: [CdkVirtualScrollViewport, CdkFixedSizeVirtualScroll, CdkVirtualForOf],
  changeDetection: ChangeDetectionStrategy.OnPush,
  host: { '[class.fill]': 'fill()' },
  template: `
    <div #gridWrap class="grid-wrap">
      <div class="grid-head" [style.paddingRight.px]="scrollbarW()">
        <div class="gc gc-rn">#</div>
        <div class="grid-head-clip">
          <div #headCells class="grid-head-cells" [style.width.px]="dataWidth()">
            @for (h of headers(); track $index) {
              <div
                class="gc"
                [class.gc-must]="mandatory().has(h)"
                [style.width.px]="effectiveColW()"
                [title]="mandatory().has(h) ? h + ' (mandatory)' : h"
              >
                {{ h }}
              </div>
            }
          </div>
        </div>
      </div>
      <cdk-virtual-scroll-viewport #viewport [itemSize]="rowHeight" class="grid-vp" [style.height.px]="fill() ? null : height()" (scroll)="onScroll($event)">
        <div
          *cdkVirtualFor="let row of shown(); let i = index; trackBy: trackByIndex"
          class="grid-row"
          [class.grid-row-blank]="isBlank(i)"
          [style.height.px]="rowHeight"
          [style.minWidth.px]="totalWidth()"
        >
          <div class="gc gc-rn">{{ isBlank(i) ? blankRowNumber() : sheetRow(i) }}</div>
          @for (h of headers(); track $index; let c = $index) {
            @if (editable()) {
              <div class="gc gc-edit" [style.width.px]="effectiveColW()" [class.cell-err]="!isBlank(i) && isError(sheetRow(i), h)">
                <input
                  class="cell-input"
                  type="text"
                  spellcheck="false"
                  [value]="show(row[c])"
                  [attr.aria-label]="h + ' row ' + (isBlank(i) ? blankRowNumber() + ' (new row)' : sheetRow(i))"
                  (change)="commit($event, i, c, row[c])"
                  (keydown.enter)="$any($event.target).blur()"
                  (keydown.escape)="revert($event, row[c])"
                />
              </div>
            } @else {
              <div class="gc" [style.width.px]="effectiveColW()" [class.cell-err]="!isBlank(i) && isError(sheetRow(i), h)" [title]="show(row[c])">{{ show(row[c]) }}</div>
            }
          }
        </div>
      </cdk-virtual-scroll-viewport>
    </div>
    @if (rows().length === 0) {
      <p class="grid-empty muted">{{ emptyText() }}</p>
    }
  `,
  styles: `
    :host {
      display: block;
    }
    :host(.fill) {
      display: flex;
      flex-direction: column;
      flex: 1 1 auto;
      min-height: clamp(16rem, 55vh, 44rem);
    }
    :host(.fill) .grid-wrap {
      flex: 1 1 auto;
      min-height: 0;
      display: flex;
      flex-direction: column;
    }
    :host(.fill) .grid-vp {
      flex: 1 1 auto;
      min-height: 0;
    }
    .grid-wrap {
      overflow: hidden;
      border: 1px solid var(--border-color);
      border-radius: var(--radius-control);
      background: #fff;
      width: 100%;
    }
    .grid-head,
    .grid-row {
      display: flex;
      align-items: stretch;
      flex: none;
      box-sizing: border-box;
    }
    .gc-must {
      background: var(--mandatory-fill);
      color: var(--body-color);
    }
    .grid-row-blank:hover .gc {
      background: #fff;
    }
    .grid-head-clip {
      flex: 1 1 auto;
      min-width: 0;
      overflow: hidden;
    }
    .grid-head-cells {
      display: flex;
      align-items: stretch;
      flex: none;
      will-change: transform;
    }
    .grid-vp {
      width: 100%;
      scrollbar-gutter: stable;
    }
    .grid-head {
      flex: none;
      background: #fff;
      border-bottom: 2px solid var(--border-subtle);
      box-shadow: 0 2px 2px -1px rgba(0, 0, 0, 0.4);
      position: relative;
      z-index: 2;
      font-weight: var(--font-weight-bold);
      color: var(--body-color);
    }
    .gc {
      flex: 0 0 auto;
      box-sizing: border-box;
      display: flex;
      align-items: center;
      padding: 0 0.6rem;
      min-height: 32px;
      height: 32px;
      overflow: hidden;
      text-overflow: ellipsis;
      white-space: nowrap;
      border-right: 1px solid var(--border-subtle);
      font-size: 13px;
    }
    .gc-rn {
      width: 56px;
      flex: 0 0 56px;
      justify-content: flex-end;
      color: var(--text-muted);
      background: var(--surface-muted);
      position: sticky;
      left: 0;
      z-index: 1;
    }
    .grid-row {
      border-bottom: 1px solid var(--border-subtle);
    }
    .grid-row:hover .gc {
      background: var(--row-highlight);
    }
    .grid-row:hover .gc-rn {
      background: var(--row-highlight);
    }
    .cell-err {
      background: var(--warning-bg) !important;
      box-shadow: inset 0 0 0 1px var(--warning);
    }
    .gc-edit {
      padding: 0;
    }
    .cell-input {
      width: 100%;
      height: 100%;
      box-sizing: border-box;
      padding: 0 0.6rem;
      border: 0;
      border-radius: 0;
      background: transparent;
      font: inherit;
      color: inherit;
      text-overflow: ellipsis;
    }
    .cell-input:hover {
      background: var(--nav-active-bg);
    }
    .cell-input:focus {
      outline: 2px solid var(--primary);
      outline-offset: -2px;
      background: #fff;
      text-overflow: clip;
    }
    .grid-empty {
      padding: 1rem;
      text-align: center;
    }
  `,
})
export class DataGridComponent implements AfterViewInit, OnDestroy {
  private readonly host = inject(ElementRef<HTMLElement>);

  readonly headers = input.required<string[]>();
  readonly rows = input.required<CellValue[][]>();
  readonly rowNumbers = input<number[]>([]);
  readonly errorCells = input<ReadonlySet<string>>(new Set());
  readonly height = input(420);
  readonly fill = input(false);
  readonly colWidth = input(150);
  readonly emptyText = input('No rows.');
  readonly mandatory = input<ReadonlySet<string>>(new Set());
  readonly blankRow = input(false);
  readonly editable = input(false);
  readonly cellEdit = output<CellEdit>();

  protected readonly shown = computed<CellValue[][]>(() => (this.blankRow() && this.rows().length > 0 ? [...this.rows(), []] : this.rows()));
  protected readonly blankRowNumber = computed(() => {
    const n = this.rowNumbers();
    return (n.length > 0 ? n[n.length - 1] : this.rows().length + 2) + 1;
  });

  protected readonly rowHeight = 32;
  protected readonly effectiveColW = signal(150);
  protected readonly scrollbarW = signal(0);
  protected readonly dataWidth = computed(() => this.headers().length * this.effectiveColW());
  protected readonly totalWidth = computed(() => ROW_NUM_WIDTH + this.dataWidth());

  protected trackByIndex = (i: number) => i;

  private readonly gridWrap = viewChild<ElementRef<HTMLElement>>('gridWrap');
  private readonly headCells = viewChild<ElementRef<HTMLElement>>('headCells');
  private readonly viewport = viewChild<CdkVirtualScrollViewport>('viewport');
  private resizeObs: ResizeObserver | null = null;

  constructor() {
    effect(() => {
      this.headers();
      this.colWidth();
      this.rows();
      queueMicrotask(() => this.layout());
    });
  }

  ngAfterViewInit(): void {
    const wrap = this.gridWrap()?.nativeElement;
    const vp = this.viewport()?.elementRef.nativeElement;
    if (typeof ResizeObserver !== 'undefined') {
      this.resizeObs = new ResizeObserver(() => this.layout());
      if (wrap) this.resizeObs.observe(wrap);
      if (vp) this.resizeObs.observe(vp);
    }
    this.layout();
  }

  ngOnDestroy(): void {
    this.resizeObs?.disconnect();
  }

  private layout(): void {
    const wrap = this.gridWrap()?.nativeElement;
    const vp = this.viewport()?.elementRef.nativeElement;
    const n = this.headers().length;
    const minW = this.colWidth();
    if (!wrap || n === 0) {
      this.effectiveColW.set(minW);
      return;
    }
    const scrollbar = vp ? Math.max(0, vp.offsetWidth - vp.clientWidth) : 0;
    this.scrollbarW.set(scrollbar);
    const available = Math.max(0, wrap.clientWidth - ROW_NUM_WIDTH - scrollbar);
    const natural = n * minW;
    const w = available > natural ? Math.floor(available / n) : minW;
    this.effectiveColW.set(w);
    this.syncHeaderScroll();
  }

  protected onScroll(ev: Event): void {
    this.syncHeaderScroll(ev.target as HTMLElement);
  }

  private syncHeaderScroll(scrollEl?: HTMLElement): void {
    const head = this.headCells()?.nativeElement;
    const vp = scrollEl ?? this.viewport()?.elementRef.nativeElement;
    if (head && vp) head.style.transform = `translateX(${-vp.scrollLeft}px)`;
  }

  protected show(v: CellValue): string {
    if (v === null || v === undefined) return '';
    if (v instanceof Date) return formatMdy(v);
    if (typeof v === 'number') return String(cleanNumber(v));
    const s = String(v);
    if (DASH_DATE.test(s)) {
      const d = parseVbaDateString(s);
      if (d) return formatMdy(d);
    }
    return s;
  }

  protected commit(ev: Event, i: number, col: number, original: CellValue | undefined): void {
    const input = ev.target as HTMLInputElement;
    const value = parseCellText(input.value, original ?? this.columnSample(col));
    if (this.isBlank(i)) {
      if (value === null) {
        input.value = '';
        return;
      }
      input.value = this.show(value);
      this.cellEdit.emit({ row: -1, col, value, isNew: true });
      return;
    }
    input.value = this.show(value);
    this.cellEdit.emit({ row: this.sheetRow(i) - 3, col, value });
  }

  protected isBlank(i: number): boolean {
    return i >= this.rows().length;
  }

  protected revert(ev: Event, original: CellValue | undefined): void {
    const input = ev.target as HTMLInputElement;
    input.value = this.show(original ?? null);
    input.blur();
  }

  private columnSample(col: number): CellValue | undefined {
    const rows = this.rows();
    for (let r = 0; r < rows.length && r < 500; r++) {
      const v = rows[r][col];
      if (v !== null && v !== undefined && v !== '') return v;
    }
    return undefined;
  }

  protected sheetRow(i: number): number {
    const n = this.rowNumbers();
    return n.length > i ? n[i] : i + 3;
  }

  protected isError(row: number, header: string): boolean {
    return this.errorCells().has(`${row}|${header.toLowerCase()}`);
  }
}