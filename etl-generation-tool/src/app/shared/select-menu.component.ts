import { ChangeDetectionStrategy, Component, ElementRef, HostListener, computed, inject, input, output, signal } from '@angular/core';

export interface SelectOption {
  value: string;
  label: string;
}

/**
 * Drop-down in the style of the header menus (ETL Source / Tool, the Compliance Manager "Add New" menu): a button with the chosen
 * text and a caret, and a white pop-up list with a tick on the chosen row. Replaces the browser's native <select> list.
 * The list is positioned on screen (fixed), so a card with overflow never cuts it off. Arrow keys, Enter and Esc work.
 */
@Component({
  selector: 'etl-select-menu',
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `
    <button
      #btn
      type="button"
      class="sm-btn"
      [class.sm-boxed]="boxed()"
      aria-haspopup="listbox"
      [attr.aria-expanded]="isOpen()"
      [attr.aria-label]="label()"
      [disabled]="disabled()"
      (click)="toggle(btn)"
      (keydown.arrowdown)="open(btn); $event.preventDefault()"
    >
      <span class="sm-text">{{ selectedLabel() }}</span>
      <span class="sm-caret" aria-hidden="true"></span>
    </button>
    @if (isOpen()) {
      <ul class="sm-list" role="listbox" [attr.aria-label]="label()" [style.top.px]="pos().top" [style.left.px]="pos().left" [style.min-width.px]="pos().width">
        @for (o of options(); track o.value; let i = $index) {
          <li role="presentation">
            <button
              type="button"
              role="option"
              class="sm-item"
              [class.sm-on]="o.value === value()"
              [class.sm-hot]="i === hot()"
              [attr.aria-selected]="o.value === value()"
              (mouseenter)="hot.set(i)"
              (click)="pick(o)"
            >
              <svg class="sm-tick" width="16" height="16" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.6" aria-hidden="true">
                @if (o.value === value()) {
                  <path d="M5 12.5l4.5 4.5L19 7.5" stroke-linecap="round" stroke-linejoin="round" />
                }
              </svg>
              {{ o.label }}
            </button>
          </li>
        }
      </ul>
    }
  `,
  styles: `
    :host { display: inline-block; position: relative; max-width: 100%; }
    .sm-btn {
      display: inline-flex; align-items: center; gap: 0.45rem; max-width: 100%; padding: 0.1rem 0.35rem 0.1rem 0;
      border: 1px solid transparent; border-radius: var(--radius-btn, 0.5rem); background: transparent;
      color: inherit; font: inherit; font-size: 0.9375rem; font-weight: 700; text-align: left; cursor: pointer;
    }
    .sm-btn:hover:not(:disabled) { color: var(--primary); }
    .sm-btn:focus-visible { outline: 0; box-shadow: var(--focus-ring, 0 0 0 0.2rem rgba(0, 112, 201, 0.35)); }
    .sm-btn:disabled { opacity: 0.6; cursor: not-allowed; }
    .sm-boxed { min-width: 11rem; justify-content: space-between; padding: 0.375rem 0.75rem; border-color: var(--control-border, #ced4da); background: #fff; font-size: var(--font-size-body, 0.875rem); }
    .sm-text { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
    .sm-caret {
      flex: none; width: 0; height: 0; border-left: 0.3rem solid transparent; border-right: 0.3rem solid transparent;
      border-top: 0.3rem solid currentColor;
    }
    .sm-list {
      position: fixed; z-index: 2000; max-height: 18rem; overflow-y: auto; margin: 0; padding: 0.25rem 0; list-style: none;
      background: #fff; border: 1px solid var(--border-color, #dee2e6); border-radius: var(--radius-control, 0.25rem);
      box-shadow: 0 6px 16px rgba(0, 0, 0, 0.2);
    }
    .sm-item {
      display: flex; align-items: center; gap: 0.6rem; width: 100%; padding: 0.5rem 1rem; border: 0; background: transparent;
      color: var(--body-color, #212529); font: inherit; font-size: var(--font-size-body, 0.875rem); text-align: left;
      white-space: nowrap; cursor: pointer;
    }
    .sm-item.sm-hot, .sm-item:focus-visible { outline: 0; background: #eef6fb; }
    .sm-item.sm-on { font-weight: 700; }
    .sm-tick { flex: none; color: var(--primary); }
  `,
})
export class SelectMenuComponent {
  private readonly host = inject<ElementRef<HTMLElement>>(ElementRef);

  readonly options = input<SelectOption[]>([]);
  readonly value = input<string | null>(null);
  readonly label = input('Select');
  readonly placeholder = input('Select…');
  /** Draw a white box with a border around the button (default: plain text with a caret). */
  readonly boxed = input(false);
  readonly disabled = input(false);
  readonly valueChange = output<string>();

  protected readonly isOpen = signal(false);
  protected readonly hot = signal(0);
  protected readonly pos = signal({ top: 0, left: 0, width: 0 });

  protected readonly selectedLabel = computed(() => this.options().find((o) => o.value === this.value())?.label ?? this.placeholder());

  protected toggle(btn: HTMLElement): void {
    if (this.isOpen()) this.isOpen.set(false);
    else this.open(btn);
  }

  protected open(btn: HTMLElement): void {
    if (this.isOpen() || this.disabled()) return;
    const r = btn.getBoundingClientRect();
    const height = Math.min(this.options().length * 38 + 10, 290);
    const top = window.innerHeight - r.bottom >= height || r.top < height ? r.bottom + 4 : r.top - height - 4;
    this.pos.set({ top, left: Math.max(8, r.left), width: r.width });
    this.hot.set(Math.max(0, this.options().findIndex((o) => o.value === this.value())));
    this.isOpen.set(true);
  }

  protected pick(o: SelectOption): void {
    this.isOpen.set(false);
    if (o.value !== this.value()) this.valueChange.emit(o.value);
  }

  @HostListener('keydown', ['$event'])
  protected onKey(ev: KeyboardEvent): void {
    const n = this.options().length;
    if (!this.isOpen() || n === 0) return;
    if (ev.key === 'ArrowDown') this.hot.update((h) => (h + 1) % n);
    else if (ev.key === 'ArrowUp') this.hot.update((h) => (h - 1 + n) % n);
    else if (ev.key === 'Enter') this.pick(this.options()[this.hot()]);
    else return;
    ev.preventDefault();
  }

  @HostListener('document:mousedown', ['$event'])
  protected onOutside(ev: MouseEvent): void {
    if (this.isOpen() && !this.host.nativeElement.contains(ev.target as Node)) this.isOpen.set(false);
  }

  @HostListener('document:keydown.escape')
  protected onEscape(): void {
    this.isOpen.set(false);
  }

  @HostListener('window:resize')
  protected onResize(): void {
    this.isOpen.set(false);
  }
}
