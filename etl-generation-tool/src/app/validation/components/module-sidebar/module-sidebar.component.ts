import { ChangeDetectionStrategy, Component, computed, inject, input, signal } from '@angular/core';
import { RouterLink } from '@angular/router';
import { ModuleGroup, ModuleOverview, WorkflowStatusService } from '../../services/workflow-status.service';
import { AppIconComponent, type IconName, moduleIconName } from '../../shared/icon.component';

/** One status per module row. Blue = file readiness (before a run); green/amber/red = the validation outcome. */
export type ModuleDotState = 'none' | 'partial' | 'ready' | 'pass' | 'warning' | 'error';

const STATE_LABEL: Record<ModuleDotState, string> = {
  none: 'Not started',
  partial: 'Files in progress',
  ready: 'Ready to validate',
  pass: 'Passed',
  warning: 'Warnings',
  error: 'Errors',
};

/**
 * The single module list in the sidebar. Every row opens the module's "Upload & validate" tab; the module page
 * itself has the "Results" tab. Presentation only: all state comes from WorkflowStatusService.
 */
@Component({
  selector: 'app-module-sidebar',
  standalone: true,
  imports: [RouterLink, AppIconComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  templateUrl: './module-sidebar.component.html',
  styleUrl: './module-sidebar.component.scss',
})
export class ModuleSidebarComponent {
  private readonly status = inject(WorkflowStatusService);

  readonly activeModuleId = input<string | null>(null);

  /** Groups expanded with the arrow (empty = all collapsed when Validation opens or after a tool switch). */
  private readonly expandedGroups = signal<ReadonlySet<string>>(new Set());

  isOpen(groupId: string): boolean {
    return this.expandedGroups().has(groupId);
  }

  toggle(groupId: string): void {
    this.expandedGroups.update((s) => {
      const next = new Set(s);
      if (next.has(groupId)) next.delete(groupId);
      else next.add(groupId);
      return next;
    });
  }

  groupIcon(groupId: string): IconName {
    return groupId === 'main' ? 'layers' : 'users';
  }

  readonly unlocked = computed(() => this.status.dataReady());

  readonly groups = computed<ModuleGroup[]>(() => this.status.groups());

  readonly summary = computed(() => `${this.status.modulesValidated()}/${this.status.moduleCount()} validated`);

  readonly summaryTitle = computed(
    () =>
      `${this.status.modulesValidated()} of ${this.status.moduleCount()} modules validated · ` +
      `${this.status.modulesReady()} of ${this.status.moduleCount()} have all files uploaded`,
  );

  linkFor(moduleId: string): string[] {
    return ['/validation/setup', moduleId];
  }

  iconFor(moduleId: string): IconName {
    return moduleIconName(moduleId);
  }

  private overviewOf(moduleId: string): ModuleOverview | undefined {
    for (const g of this.groups()) {
      const hit = g.modules.find((m) => m.id === moduleId);
      if (hit) return hit;
    }
    return undefined;
  }

  /** The furthest stage the module has reached: validation outcome if it has been run, otherwise file readiness. */
  stateOf(moduleId: string): ModuleDotState {
    const m = this.overviewOf(moduleId);
    if (!m) {
      return 'none';
    }
    if (m.resultState !== 'none') {
      return m.resultState;
    }
    return m.setupState;
  }

  stateLabel(moduleId: string): string {
    return STATE_LABEL[this.stateOf(moduleId)];
  }

  /** Tooltip text: the status word plus the detail line. */
  titleOf(moduleId: string): string {
    const m = this.overviewOf(moduleId);
    if (!m) {
      return '';
    }
    const detail = m.resultState !== 'none' ? this.status.resultTitle(m) : this.status.setupTitle(m);
    return `${m.label}: ${this.stateLabel(moduleId)} — ${detail}`;
  }
}
