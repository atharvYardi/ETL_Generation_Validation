import { ChangeDetectionStrategy, Component, inject } from '@angular/core';
import { RouterLink } from '@angular/router';
import { WorkflowStatusService } from '../../services/workflow-status.service';
import { ValidationPlatformService } from '../../services/validation-platform.service';
import { AppIconComponent, type IconName, moduleIconName } from '../../shared/icon.component';

/** Overview: what to do next, how far each module is, and shortcuts into Setup / Results. */
@Component({
  selector: 'app-home-page',
  standalone: true,
  imports: [RouterLink, AppIconComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  templateUrl: './home-page.component.html',
  styleUrl: './home-page.component.scss',
})
export class HomePageComponent {
  readonly status = inject(WorkflowStatusService);
  readonly platform = inject(ValidationPlatformService);

  /** Icon for a module row (display only). */
  moduleIcon(moduleId: string): IconName {
    return moduleIconName(moduleId);
  }
}
