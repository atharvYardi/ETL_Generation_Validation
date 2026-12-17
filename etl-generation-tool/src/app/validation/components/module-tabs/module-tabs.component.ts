import { ChangeDetectionStrategy, Component, computed, inject, input } from '@angular/core';
import { RouterLink } from '@angular/router';
import { WorkflowStatusService } from '../../services/workflow-status.service';
import { AppIconComponent, type IconName } from '../../shared/icon.component';

interface TabChip {
  tone: 'neutral' | 'blue' | 'pass' | 'warning' | 'error';
  icon: IconName;
  text: string;
}

/**
 * The two views of one module: "Upload & validate" and "Results".
 *
 * These are links to two different routes (/setup/:id and /results/:id), so they are marked up as a navigation list
 * with aria-current="page", not as role="tablist" (that role is only for panels that switch inside one page).
 * Both tabs are always reachable; a module that has not been run simply shows an empty state on Results.
 * Presentation only: the chips are read from WorkflowStatusService.
 */
@Component({
  selector: 'app-module-tabs',
  standalone: true,
  imports: [RouterLink, AppIconComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  templateUrl: './module-tabs.component.html',
  styleUrl: './module-tabs.component.scss',
})
export class ModuleTabsComponent {
  private readonly status = inject(WorkflowStatusService);

  readonly moduleId = input.required<string>();
  readonly active = input.required<'setup' | 'results'>();

  private readonly overview = computed(() => this.status.overview().find((m) => m.id === this.moduleId()));

  readonly label = computed(() => this.overview()?.label ?? 'Module');

  readonly setupLink = computed(() => ['/validation/setup', this.moduleId()]);
  readonly resultsLink = computed(() => ['/validation/results', this.moduleId()]);

  /** Files stage: how far the uploads are. Same blue family as the sidebar dot. */
  readonly setupChip = computed((): TabChip => {
    switch (this.overview()?.setupState) {
      case 'ready':
        return { tone: 'blue', icon: 'play', text: 'Ready' };
      case 'partial':
        return { tone: 'blue', icon: 'clock', text: 'In progress' };
      default:
        return { tone: 'neutral', icon: 'clock', text: 'Not started' };
    }
  });

  /** Outcome stage: the last validation result. Same green / amber / red as the sidebar dot. */
  readonly resultChip = computed((): TabChip => {
    switch (this.overview()?.resultState) {
      case 'pass':
        return { tone: 'pass', icon: 'check-circle', text: 'Passed' };
      case 'warning':
        return { tone: 'warning', icon: 'alert-triangle', text: 'Warnings' };
      case 'error':
        return { tone: 'error', icon: 'x-circle', text: 'Errors' };
      default:
        return { tone: 'neutral', icon: 'clock', text: 'Not run' };
    }
  });
}
