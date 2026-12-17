import { ChangeDetectionStrategy, Component, computed, inject } from '@angular/core';
import { RouterLink } from '@angular/router';
import { WorkflowStatusService } from '../../services/workflow-status.service';
import { AppIconComponent, type IconName } from '../../shared/icon.component';
import { currentPathSignal } from '../../utils/router-url';

interface NavItem {
  id: string;
  label: string;
  icon: IconName;
  link: string[];
  enabled: boolean;
  hint: string;
}

/**
 * Project-level pages at the top of the sidebar: Data setup, Overview and Client report.
 * Validate and Results are not listed here; they are the two tabs inside each module (see the module list below).
 */
@Component({
  selector: 'app-primary-nav',
  standalone: true,
  imports: [RouterLink, AppIconComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  templateUrl: './primary-nav.component.html',
  styleUrl: './primary-nav.component.scss',
})
export class PrimaryNavComponent {
  readonly status = inject(WorkflowStatusService);
  private readonly path = currentPathSignal();

  readonly items = computed<NavItem[]>(() => {
    const ready = this.status.dataReady();
    return [
      {
        id: 'data-setup',
        label: 'Data setup',
        icon: 'upload-cloud',
        link: ['/validation/data-setup'],
        enabled: true,
        hint: ready ? 'Shared files loaded' : 'Upload the Compliance Workbook (Property Matrix is optional)',
      },
      {
        id: 'overview',
        label: 'Overview',
        icon: 'home',
        link: ['/validation/home'],
        enabled: ready,
        hint: ready ? 'Summary of all modules and properties' : 'Unlocks after Data setup',
      },
      {
        id: 'client-report',
        label: 'Client report',
        icon: 'file-search',
        link: ['/validation/results/client-validation-report'],
        enabled: ready,
        hint: ready ? 'Client-facing comparison workbook' : 'Unlocks after Data setup',
      },
    ];
  });

  isActive(item: NavItem): boolean {
    const p = this.path();
    switch (item.id) {
      case 'data-setup':
        return p.startsWith('/data-setup') || p === '/';
      case 'overview':
        return p.startsWith('/home');
      case 'client-report':
        return p.includes('client-validation-report');
      default:
        return false;
    }
  }
}
