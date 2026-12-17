import { ChangeDetectionStrategy, Component, inject } from '@angular/core';
import { RouterOutlet } from '@angular/router';
import { ToastService } from './core/services/toast.service';

@Component({
  selector: 'etl-root',
  imports: [RouterOutlet],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `
    <router-outlet />
    <div class="toast-stack" aria-live="polite">
      @for (t of toast.toasts(); track t.id) {
        <div class="toast" [class]="'toast toast-' + t.kind" role="status">
          <span>{{ t.message }}</span>
          <button type="button" class="toast-close" aria-label="Dismiss" (click)="toast.dismiss(t.id)">×</button>
        </div>
      }
    </div>
  `,
  styles: `
    /* ngx-toastr look of Compliance Manager: bottom right, filled with the theme colours, close button */
    .toast-stack {
      position: fixed;
      bottom: 12px;
      right: 12px;
      z-index: 2100;
      display: grid;
      gap: 8px;
      width: min(420px, calc(100vw - 24px));
    }
    .toast {
      display: flex;
      align-items: flex-start;
      justify-content: space-between;
      gap: 0.75rem;
      padding: 0.9rem 1rem;
      border-radius: var(--radius-control);
      background: var(--info);
      color: var(--body-color);
      box-shadow: 0 0 12px rgba(0, 0, 0, 0.3);
      font-size: var(--font-size-body);
    }
    .toast-success { background: var(--success); color: var(--body-color); }
    .toast-error { background: var(--danger); color: #fff; }
    .toast-warning { background: var(--warning); color: var(--body-color); }
    .toast-close { border: none; background: transparent; font-size: 1.25rem; line-height: 1; cursor: pointer; color: inherit; opacity: 0.8; }
    .toast-close:hover { opacity: 1; }
    .toast-close:focus-visible { outline: 2px solid currentColor; outline-offset: 2px; }
  `,
})
export class App {
  protected readonly toast = inject(ToastService);
}
