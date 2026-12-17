import { ChangeDetectionStrategy, Component, OnInit, computed, inject, signal } from '@angular/core';
import { CommonModule } from '@angular/common';
import { ActivatedRoute, Router } from '@angular/router';
import { validationModulesForPlatform } from '../../models/module-definitions';
import { PropertyBatchService } from '../../services/property-batch.service';
import { ValidationPlatformService } from '../../services/validation-platform.service';
import { WorkbookSessionService } from '../../services/workbook-session.service';
import { BatchModuleWorkspaceComponent } from '../batch-module-workspace/batch-module-workspace.component';

@Component({
  selector: 'app-setup-module-page',
  standalone: true,
  imports: [CommonModule, BatchModuleWorkspaceComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  templateUrl: './setup-module-page.component.html',
  styleUrl: './setup-module-page.component.scss',
})
export class SetupModulePageComponent implements OnInit {
  private readonly route = inject(ActivatedRoute);
  private readonly router = inject(Router);
  readonly batch = inject(PropertyBatchService);
  readonly session = inject(WorkbookSessionService);
  readonly platform = inject(ValidationPlatformService);

  readonly ready = signal(false);
  readonly validateBusy = signal(false);
  readonly moduleId = signal<string>('property');

  readonly activeModule = computed(() =>
    validationModulesForPlatform(this.platform.platformId()).find((m) => m.id === this.moduleId()),
  );

  readonly sectionLabel = computed(() => {
    const mod = this.activeModule();
    if (!mod) {
      return 'Setup';
    }
    return mod.group === 'main' ? 'Property & Setup' : 'Tenant & Financial';
  });

  ngOnInit(): void {
    this.route.paramMap.subscribe((params) => {
      const id = params.get('moduleId') ?? 'property';
      this.moduleId.set(id);
    });

    if (!this.platform.platform().templateReady) {
      this.ready.set(true);
      return;
    }
    void this.session.initialize().then(() => {
      this.ready.set(true);
      const mod = this.session.moduleDefinition(this.moduleId());
      if (mod) {
        this.session.setModuleEnabled(mod.sheet, mod.enableRow, true);
      }
    });
  }

  async onValidateModule(): Promise<void> {
    const moduleId = this.moduleId();
    this.validateBusy.set(true);
    try {
      if (this.batch.properties().length > 0) {
        await this.batch.runModuleForAllProperties(moduleId);
      } else {
        await this.session.runModuleValidation(moduleId);
        this.batch.setLastValidatedModuleId(moduleId);
      }
      await this.router.navigate(['/validation/results', moduleId]);
    } finally {
      this.validateBusy.set(false);
    }
  }
}
