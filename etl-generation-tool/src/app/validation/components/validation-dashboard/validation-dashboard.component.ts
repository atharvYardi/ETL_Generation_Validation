import { Component, effect, inject, untracked } from '@angular/core';
import { Router, RouterOutlet } from '@angular/router';
import { WorkflowStatusService } from '../../services/workflow-status.service';

/**
 * Validation Tool inside the ETL Generation and Validation Tool (route `/validation`): the page area with the title bar.
 * The shared header carries the platform selector and version (see ValidationHeaderControlsComponent), and the Validation
 * navigation (sections and modules) is shown in the left sidebar (see ValidationSidebarComponent), so this component has
 * no header or sidebar of its own.
 */
@Component({
  selector: 'app-validation-dashboard',
  standalone: true,
  imports: [RouterOutlet],
  templateUrl: './validation-dashboard.component.html',
  styleUrl: './validation-dashboard.component.scss',
})
export class ValidationDashboardComponent {
  private readonly status = inject(WorkflowStatusService);
  private readonly router = inject(Router);

  constructor() {
    // Guards only run on navigation. If the shared files disappear while a module page is open
    // (e.g. the session is cleared), send the user back to Data Setup as well.
    effect(() => {
      if (this.status.dataReady()) {
        return;
      }
      untracked(() => {
        if (!this.router.url.startsWith('/validation/data-setup')) {
          void this.router.navigate(['/validation/data-setup']);
        }
      });
    });
  }
}
