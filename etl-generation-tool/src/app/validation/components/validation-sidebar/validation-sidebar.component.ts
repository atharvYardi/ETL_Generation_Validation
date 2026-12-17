import { ChangeDetectionStrategy, Component, computed } from '@angular/core';
import { currentPathSignal } from '../../utils/router-url';
import { PrimaryNavComponent } from '../primary-nav/primary-nav.component';
import { ModuleSidebarComponent } from '../module-sidebar/module-sidebar.component';

/**
 * Navigation of the Validation Tool (section links and the module list), shown in the left sidebar of the ETL Generation Tool
 * while "Validation" is selected. It is the same pair of components the standalone Validation Tool shows in its own sidebar.
 */
@Component({
  selector: 'app-validation-sidebar',
  standalone: true,
  imports: [PrimaryNavComponent, ModuleSidebarComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `
    <div class="vt-root vt-sidebar">
      <app-primary-nav />
      <app-module-sidebar [activeModuleId]="routeModuleId()" />
    </div>
  `,
  styles: `
    :host {
      display: block;
    }
  `,
})
export class ValidationSidebarComponent {
  private readonly path = currentPathSignal();

  /** Module id in the current URL (`/setup/:id` or `/results/:id`), used to highlight the sidebar row. */
  protected readonly routeModuleId = computed<string | null>(() => {
    const m = this.path().match(/^\/(?:setup|results)\/([^/?#]+)/);
    if (!m || m[1] === 'client-validation-report') {
      return null;
    }
    return decodeURIComponent(m[1]);
  });
}
