import { Injectable, signal } from '@angular/core';

export interface Toast {
  id: number;
  kind: 'success' | 'error' | 'info' | 'warning';
  message: string;
}

@Injectable({ providedIn: 'root' })
export class ToastService {
  private seq = 1;
  readonly toasts = signal<Toast[]>([]);

  show(kind: Toast['kind'], message: string, ms = 6000): void {
    const id = this.seq++;
    this.toasts.update((t) => [...t, { id, kind, message }]);
    setTimeout(() => this.dismiss(id), ms);
  }

  success(m: string): void {
    this.show('success', m);
  }
  error(m: string): void {
    this.show('error', m, 9000);
  }
  info(m: string): void {
    this.show('info', m);
  }
  warning(m: string): void {
    this.show('warning', m, 8000);
  }

  dismiss(id: number): void {
    this.toasts.update((t) => t.filter((x) => x.id !== id));
  }
}
