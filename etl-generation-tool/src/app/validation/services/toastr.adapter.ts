import { Injectable, inject } from '@angular/core';
import { ToastService } from '../../core/services/toast.service';

/**
 * The Validation Tool shows its messages with ngx-toastr's `show / success / info / warning / error(message, title)`.
 * Inside the ETL Generation Tool the same calls are shown with the ETL tool's own toasts (same look as everywhere else),
 * so the copied tool needs no extra toast library.
 */
@Injectable({ providedIn: 'root' })
export class ToastrService {
  private readonly toasts = inject(ToastService);

  private text(message: string, title?: string): string {
    return title ? `${title}: ${message}` : message;
  }

  show(message: string, title?: string, _override?: unknown, kind: 'info' | 'warning' | 'error' | 'success' = 'info'): void {
    this.toasts.show(kind, this.text(message, title), kind === 'error' ? 9000 : kind === 'warning' ? 8000 : 6000);
  }
  success(message: string, title?: string): void {
    this.toasts.success(this.text(message, title));
  }
  info(message: string, title?: string): void {
    this.toasts.info(this.text(message, title));
  }
  warning(message: string, title?: string): void {
    this.toasts.warning(this.text(message, title));
  }
  error(message: string, title?: string): void {
    this.toasts.error(this.text(message, title));
  }
}
