import { ChangeDetectionStrategy, Component, computed, inject, signal } from '@angular/core';
import { CoaRow, CoaService } from '../../core/coa/coa.service';

@Component({
  selector: 'etl-coa-mapping',
  changeDetection: ChangeDetectionStrategy.OnPush,
  templateUrl: './coa-mapping.component.html',
  styleUrl: './coa-mapping.component.scss',
})
export class CoaMappingComponent {
  protected readonly svc = inject(CoaService);
  protected readonly typeOptions = ['Charge', 'Prepayment'];
  protected readonly query = signal('');

  protected readonly visible = computed(() => {
    const q = this.query().trim().toLowerCase();
    return this.svc
      .rows()
      .map((r, i) => ({ r, i }))
      .filter(({ r }) => !q || [r.source, r.voyager, r.description, r.chargeType].some((v) => v.toLowerCase().includes(q)));
  });

  protected set(i: number, field: keyof CoaRow, ev: Event): void {
    this.svc.update(i, { [field]: (ev.target as HTMLInputElement | HTMLSelectElement).value } as Partial<CoaRow>);
  }

  protected async onImport(ev: Event): Promise<void> {
    const input = ev.target as HTMLInputElement;
    const f = input.files?.[0];
    if (f) await this.svc.importFile(f);
    input.value = '';
  }
}
