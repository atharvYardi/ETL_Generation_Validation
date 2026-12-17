import { ChangeDetectionStrategy, Component, effect, inject, untracked } from '@angular/core';
import { ValidationPlatformService } from '../../services/validation-platform.service';
import { WorkbookSessionService } from '../../services/workbook-session.service';
import { PropertyBatchService } from '../../services/property-batch.service';
import { SetupWorkflowService } from '../../services/setup-workflow.service';

/**
 * Validation header hook: keeps uploads in sync when ETL Source (platform) changes. Version is shown under Help → Release Updates.
 * The platform is chosen with
 * the shared ETL Source dropdown; this component starts the Validation data clean whenever that choice differs from the
 * platform the current uploads and results belong to (switched here, or in the ETL Generation tool in the meantime).
 */
@Component({
  selector: 'app-validation-header-controls',
  standalone: true,
  changeDetection: ChangeDetectionStrategy.OnPush,
  host: { style: 'display: contents' },
  template: ``,
})
export class ValidationHeaderControlsComponent {
  readonly platformService = inject(ValidationPlatformService);
  private readonly session = inject(WorkbookSessionService);
  private readonly batch = inject(PropertyBatchService);
  private readonly setupWorkflow = inject(SetupWorkflowService);

  constructor() {
    effect(() => {
      const id = this.platformService.platformId();
      untracked(() => {
        if (id === this.platformService.appliedPlatformId) return;
        this.platformService.appliedPlatformId = id;
        this.onPlatformChanged();
      });
    });
  }

  private onPlatformChanged(): void {
    this.batch.onPlatformChanged();
    // Start the new platform clean: drop the previous platform's uploads and validation results.
    // (Data Setup then shows empty and the guard sends the user back there.)
    this.batch.clearAllData();
    this.batch.lastValidatedModuleId.set(null);
    this.setupWorkflow.reset();
    void this.session.reinitializeForPlatform();
  }
}
