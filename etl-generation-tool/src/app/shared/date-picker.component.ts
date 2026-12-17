import { ChangeDetectionStrategy, Component, ElementRef, HostListener, computed, inject, input, output, signal } from '@angular/core';
import { formatMdy, parseVbaDateString, utcDate } from '../core/etl/excel-dates';

const MONTHS = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const WEEKDAYS = ['Su', 'Mo', 'Tu', 'We', 'Th', 'Fr', 'Sa'];

interface Day {
  date: Date;
  label: number;
  outside: boolean;
  today: boolean;
  selected: boolean;
}

const iso = (d: Date): string => `${String(d.getUTCFullYear()).padStart(4, '0')}-${String(d.getUTCMonth() + 1).padStart(2, '0')}-${String(d.getUTCDate()).padStart(2, '0')}`;

/** The value of the date as the app stores it: yyyy-MM-dd, or '' when empty / not a date. */
function toDate(value: string): Date | null {
  const s = (value ?? '').trim();
  if (s === '') return null;
  const m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s);
  if (m) {
    const d = utcDate(+m[1], +m[2], +m[3]);
    return d.getUTCMonth() === +m[2] - 1 ? d : null;
  }
  return parseVbaDateString(s);
}

/**
 * Date field with the Compliance Manager calendar: a text box that shows and accepts m/d/yyyy (6/12/2008) with a calendar button,
 * and a pop-up with the month and year in the header, Su-Sa columns, today ringed and the days of the neighbouring months greyed.
 * The value is exchanged as yyyy-MM-dd (what the ETL modules read).
 */
@Component({
  selector: 'etl-date-picker',
  changeDetection: ChangeDetectionStrategy.OnPush,
  // inside a <label>, a click on the calendar must not be forwarded to the text box (it would open the calendar again)
  host: { '(click)': '$event.preventDefault()' },
  template: `
    <div class="dp-field">
      <input
        #box
        class="form-control dp-input"
        type="text"
        inputmode="numeric"
        autocomplete="off"
        [value]="text()"
        [placeholder]="placeholder()"
        [attr.aria-label]="label()"
        (focus)="open(box)"
        (click)="open(box)"
        (blur)="commitText(box)"
        (keydown.enter)="commitText(box); close()"
        (keydown.escape)="close()"
      />
      <button type="button" class="dp-icon" tabindex="-1" aria-label="Open calendar" (mousedown)="$event.preventDefault()" (click)="toggle(box)">
        <svg viewBox="0 0 16 16" width="15" height="15" aria-hidden="true"><path fill="currentColor" d="M3.5 0a.5.5 0 0 1 .5.5V1h8V.5a.5.5 0 0 1 1 0V1h1a2 2 0 0 1 2 2v11a2 2 0 0 1-2 2H2a2 2 0 0 1-2-2V3a2 2 0 0 1 2-2h1V.5a.5.5 0 0 1 .5-.5zM1 4v10a1 1 0 0 0 1 1h12a1 1 0 0 0 1-1V4H1zm1.5 2h2v2h-2V6zm3.5 0h2v2H6V6zm3.5 0h2v2h-2V6zM2.5 9.5h2v2h-2v-2zm3.5 0h2v2H6v-2z"/></svg>
      </button>
    </div>
    @if (isOpen()) {
      <div class="dp-pop" role="dialog" aria-label="Choose a date" [style.top.px]="pos().top" [style.left.px]="pos().left" (mousedown)="$event.preventDefault()">
        <div class="dp-head">
          <button type="button" class="dp-nav" aria-label="Previous" (click)="step(-1)">
            <svg viewBox="0 0 10 16" width="9" height="14" aria-hidden="true"><path d="M8 1 2 8l6 7" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"/></svg>
          </button>
          <button type="button" class="dp-title" (click)="monthView.set(!monthView())">
            {{ monthView() ? view().getUTCFullYear() : monthName() + ' ' + view().getUTCFullYear() }}
            <svg viewBox="0 0 12 8" width="9" height="7" aria-hidden="true" [class.open]="monthView()"><path d="M1 7l5-5 5 5" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"/></svg>
          </button>
          <button type="button" class="dp-nav" aria-label="Next" (click)="step(1)">
            <svg viewBox="0 0 10 16" width="9" height="14" aria-hidden="true"><path d="M2 1l6 7-6 7" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" stroke-linejoin="round"/></svg>
          </button>
        </div>
        @if (monthView()) {
          <div class="dp-months">
            @for (m of months; track m; let i = $index) {
              <button type="button" class="dp-month" [class.current]="i === view().getUTCMonth()" (click)="pickMonth(i)">{{ m.slice(0, 3) }}</button>
            }
          </div>
        } @else {
          <div class="dp-grid">
            @for (w of weekdays; track w) {
              <span class="dp-dow">{{ w }}</span>
            }
            @for (d of days(); track d.date.getTime()) {
              <button type="button" class="dp-day" [class.outside]="d.outside" [class.today]="d.today" [class.selected]="d.selected" (click)="pick(d.date)">{{ d.label }}</button>
            }
          </div>
        }
        <div class="dp-foot">
          <button type="button" class="dp-link" (click)="pick(todayDate())">Today</button>
          @if (value() !== '') {
            <button type="button" class="dp-link" (click)="clear()">Clear</button>
          }
        </div>
      </div>
    }
  `,
  styles: `
    :host {
      display: block;
      position: relative;
      width: 100%;
      max-width: 100%;
      min-width: 0;
      box-sizing: border-box;
    }
    .dp-field {
      position: relative;
      width: 100%;
      max-width: 100%;
    }
    .dp-input {
      width: 100%;
      max-width: 100%;
      box-sizing: border-box;
      padding-right: 2.2rem;
    }
    .dp-icon {
      position: absolute; right: 1px; top: 1px; bottom: 1px; width: 2.1rem; border: 0; background: transparent;
      color: #495057; cursor: pointer; display: flex; align-items: center; justify-content: center; border-radius: 0 4px 4px 0;
    }
    .dp-icon:hover { color: var(--primary); }
    .dp-pop {
      position: fixed; z-index: 2000; width: 232px; padding: 8px 8px 6px; background: #fff; border-radius: 8px;
      box-shadow: 0 4px 14px rgba(0, 0, 0, 0.22); font-size: 13px; color: #212529; user-select: none;
    }
    .dp-head { display: flex; align-items: center; gap: 4px; margin-bottom: 6px; }
    .dp-nav {
      width: 26px; height: 26px; border: 0; border-radius: 50%; background: #e9ecef; color: #212529; cursor: pointer;
      display: flex; align-items: center; justify-content: center; flex: none;
    }
    .dp-nav:hover { background: #dde1e5; }
    .dp-title {
      flex: 1; height: 26px; border: 0; border-radius: 13px; background: #e9ecef; font-weight: 700; font-size: 12.5px;
      color: #212529; cursor: pointer; display: flex; align-items: center; justify-content: center; gap: 6px;
    }
    .dp-title:hover { background: #dde1e5; }
    .dp-title svg { transition: transform 0.15s; }
    .dp-title svg.open { transform: rotate(180deg); }
    .dp-grid { display: grid; grid-template-columns: repeat(7, 1fr); row-gap: 2px; text-align: center; }
    .dp-dow { font-weight: 700; font-size: 12px; padding: 4px 0 6px; }
    .dp-day {
      width: 30px; height: 30px; margin: 0 auto; border: 1px solid transparent; border-radius: 50%; background: transparent;
      font-size: 12.5px; color: #212529; cursor: pointer; padding: 0;
    }
    .dp-day:hover { background: var(--primary-bg); }
    .dp-day.outside { color: #c4c8cc; }
    .dp-day.today { border-color: #6c757d; }
    .dp-day.selected { background: var(--primary); border-color: var(--primary); color: #fff; font-weight: 700; }
    .dp-months { display: grid; grid-template-columns: repeat(3, 1fr); gap: 6px; padding: 6px 2px; }
    .dp-month { height: 34px; border: 0; border-radius: 17px; background: transparent; font-size: 13px; cursor: pointer; }
    .dp-month:hover { background: var(--primary-bg); }
    .dp-month.current { background: var(--primary); color: #fff; font-weight: 700; }
    .dp-foot { display: flex; justify-content: space-between; padding: 4px 6px 0; }
    .dp-link { border: 0; background: transparent; color: var(--primary); font-size: 12px; cursor: pointer; padding: 2px 0; }
    .dp-link:hover { text-decoration: underline; }
  `,
})
export class DatePickerComponent {
  private readonly host = inject<ElementRef<HTMLElement>>(ElementRef);

  /** yyyy-MM-dd, or empty. */
  readonly value = input('');
  readonly placeholder = input('m/d/yyyy');
  readonly label = input('Date');
  readonly valueChange = output<string>();

  protected readonly months = MONTHS;
  protected readonly weekdays = WEEKDAYS;
  protected readonly isOpen = signal(false);
  protected readonly monthView = signal(false);
  protected readonly view = signal(utcDate(new Date().getFullYear(), new Date().getMonth() + 1, 1));
  protected readonly pos = signal({ top: 0, left: 0 });
  private readonly selected = computed(() => toDate(this.value()));
  protected readonly text = computed(() => {
    const d = this.selected();
    return d ? formatMdy(d) : this.value().trim();
  });
  protected readonly monthName = computed(() => MONTHS[this.view().getUTCMonth()]);

  protected todayDate(): Date {
    const n = new Date();
    return utcDate(n.getFullYear(), n.getMonth() + 1, n.getDate());
  }

  protected readonly days = computed<Day[]>(() => {
    const v = this.view();
    const first = utcDate(v.getUTCFullYear(), v.getUTCMonth() + 1, 1);
    const start = new Date(first.getTime() - first.getUTCDay() * 86_400_000);
    const sel = this.selected();
    const today = this.todayDate();
    return Array.from({ length: 42 }, (_, i) => {
      const date = new Date(start.getTime() + i * 86_400_000);
      return {
        date,
        label: date.getUTCDate(),
        outside: date.getUTCMonth() !== v.getUTCMonth(),
        today: date.getTime() === today.getTime(),
        selected: !!sel && date.getTime() === sel.getTime(),
      };
    });
  });

  protected open(box: HTMLElement): void {
    if (this.isOpen()) return;
    const d = this.selected() ?? this.todayDate();
    this.view.set(utcDate(d.getUTCFullYear(), d.getUTCMonth() + 1, 1));
    this.monthView.set(false);
    const r = box.getBoundingClientRect();
    const height = 300;
    const top = window.innerHeight - r.bottom >= height || r.top < height ? r.bottom + 4 : r.top - height - 4;
    this.pos.set({ top, left: Math.max(8, Math.min(r.left, window.innerWidth - 240)) });
    this.isOpen.set(true);
  }

  protected toggle(box: HTMLElement): void {
    if (this.isOpen()) this.close();
    else this.open(box);
  }

  protected close(): void {
    this.isOpen.set(false);
  }

  protected step(dir: number): void {
    const v = this.view();
    this.view.set(this.monthView() ? utcDate(v.getUTCFullYear() + dir, v.getUTCMonth() + 1, 1) : utcDate(v.getUTCFullYear(), v.getUTCMonth() + 1 + dir, 1));
  }

  protected pickMonth(i: number): void {
    this.view.set(utcDate(this.view().getUTCFullYear(), i + 1, 1));
    this.monthView.set(false);
  }

  protected pick(d: Date): void {
    this.valueChange.emit(iso(d));
    this.close();
  }

  protected clear(): void {
    this.valueChange.emit('');
    this.close();
  }

  /** Typed text: m/d/yyyy (also 6-12-2008 or 2008-12-06). Not a date: back to the last good value. */
  protected commitText(box: HTMLInputElement): void {
    const s = box.value.trim();
    if (s === this.text()) return;
    if (s === '') {
      this.valueChange.emit('');
      return;
    }
    const d = parseVbaDateString(s);
    if (d) {
      this.valueChange.emit(iso(d));
      box.value = formatMdy(d);
    } else {
      box.value = this.text(); // not a date: back to the stored value
    }
  }

  @HostListener('document:mousedown', ['$event'])
  protected onOutside(ev: MouseEvent): void {
    if (this.isOpen() && !this.host.nativeElement.contains(ev.target as Node)) this.close();
  }

  @HostListener('window:resize')
  @HostListener('window:scroll')
  protected onViewportChange(): void {
    if (this.isOpen()) this.close();
  }
}
