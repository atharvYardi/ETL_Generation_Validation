import { ChangeDetectionStrategy, Component, computed, inject } from '@angular/core';
import { Router } from '@angular/router';
import { WorkflowStatusService } from '../../services/workflow-status.service';
import { BatchBulkMatrixUploadComponent } from '../batch-bulk-matrix-upload/batch-bulk-matrix-upload.component';

/**
 * Mandatory first page, laid out like the ETL Generation Dashboard (header, step bar, "Upload Source Files").
 * The Property Matrix and Compliance Workbook are uploaded here once; they are kept in the session
 * (PropertyBatchService) and every module reuses them. The modules are opened from the sidebar once both are loaded.
 */
@Component({
  selector: 'app-data-setup-page',
  standalone: true,
  imports: [BatchBulkMatrixUploadComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  templateUrl: './data-setup-page.component.html',
  styleUrl: './data-setup-page.component.scss',
})
export class DataSetupPageComponent {
  private readonly status = inject(WorkflowStatusService);
  private readonly router = inject(Router);

  /** The 3-step bar: which step is done and which one is next (display only). */
  protected readonly steps = computed(() => {
    const ready = this.status.dataReady();
    const flags = [ready, ready && this.status.modulesReady() > 0, this.status.modulesValidated() > 0];
    const next = flags.findIndex((f) => !f);
    return [
      { n: 1, label: 'Upload Files' },
      { n: 2, label: 'Select Modules' },
      { n: 3, label: 'Validate' },
    ].map((s, i) => ({ ...s, done: flags[i], active: i === next }));
  });

  protected readonly canOpenReport = computed(() => this.status.modulesValidated() > 0);

  /** Next is available once the Compliance Workbook is loaded (same rule that unlocks the modules in the sidebar). */
  protected readonly canGoNext = computed(() => this.status.dataReady());

  protected readonly nextHint = computed(() =>
    this.canGoNext() ? 'Files loaded. Continue to the first module.' : 'Upload the Compliance Workbook to continue.',
  );

  /** Opens the first module (Property), like the first entry of the sidebar. */
  protected goNext(): void {
    if (!this.canGoNext()) return;
    const first = this.status.groups()[0]?.modules[0]?.id ?? 'property';
    void this.router.navigate(['/validation/setup', first]);
  }

  protected openReport(): void {
    void this.router.navigate(['/validation/results', 'client-validation-report']);
  }
}
