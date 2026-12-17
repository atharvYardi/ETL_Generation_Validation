import { ChangeDetectionStrategy, Component, inject, signal } from '@angular/core';
import { DEFAULT_PROGRAM_RULES, MATRIX_FIELDS, MatrixField, PROJECT_TYPES } from '../../core/etl/layout-mapping';
import { LayoutService } from '../../core/layout/layout.service';
import { EtlStateService } from '../../core/services/etl-state.service';
import { ToastService } from '../../core/services/toast.service';

/** Tools > Layout Mapping: how this client's Property Matrix and Compliance Workbook name things. */
@Component({
  selector: 'etl-layout-mapping',
  changeDetection: ChangeDetectionStrategy.OnPush,
  templateUrl: './layout-mapping.component.html',
  styleUrl: './layout-mapping.component.scss',
})
export class LayoutMappingComponent {
  protected readonly svc = inject(LayoutService);
  private readonly state = inject(EtlStateService);
  private readonly toast = inject(ToastService);

  protected readonly fields = MATRIX_FIELDS;
  protected readonly types = PROJECT_TYPES;
  protected readonly defaults = DEFAULT_PROGRAM_RULES;
  protected readonly newName = signal('');
  protected readonly detecting = signal(false);

  protected value(ev: Event): string {
    return (ev.target as HTMLInputElement | HTMLSelectElement).value;
  }

  protected setField(field: MatrixField, ev: Event): void {
    this.svc.setMatrixField(field, this.value(ev));
  }

  protected add(): void {
    if (this.svc.create(this.newName())) this.newName.set('');
  }

  protected remove(): void {
    const name = this.svc.activeName();
    if (name && confirm(`Delete the layout "${name}"?`)) this.svc.removeActive();
  }

  /** Fills the layout from the Property Matrix / Compliance Workbooks added on the Dashboard. */
  protected async detect(): Promise<void> {
    if (this.state.sharedWorkbookCount('matrix') + this.state.sharedWorkbookCount('compliance') === 0) {
      this.toast.warning('Add the Property Matrix and/or Compliance Workbooks on the Dashboard first, then detect.');
      return;
    }
    this.detecting.set(true);
    try {
      this.svc.replace(await this.state.suggestLayout());
      this.toast.success('Layout filled in from your files. Check each entry, then save.');
    } catch (e) {
      this.toast.error(`Could not read the files: ${e instanceof Error ? e.message : e}`);
    } finally {
      this.detecting.set(false);
    }
  }

  protected async onImport(ev: Event): Promise<void> {
    const input = ev.target as HTMLInputElement;
    const f = input.files?.[0];
    if (f) await this.svc.importFile(f);
    input.value = '';
  }
}
