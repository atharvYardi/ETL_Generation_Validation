import { Injectable, computed, inject } from '@angular/core';
import { validationModulesForPlatform } from '../models/module-definitions';
import { jobKey } from '../utils/validation-job.utils';
import { buildingComplianceSlotKey } from './module-slot.registry';
import { PropertyBatchService } from './property-batch.service';
import { ValidationPlatformService } from './validation-platform.service';

/** Files uploaded for the module: none of the properties / some / all. */
export type SetupState = 'none' | 'partial' | 'ready';
/** Worst validation outcome across properties for the module. */
export type ResultState = 'none' | 'pass' | 'warning' | 'error';

export interface ModuleOverview {
  id: string;
  label: string;
  group: 'main' | 'tenant';
  propertyTotal: number;
  /** Properties that have every required file for this module. */
  propertiesReady: number;
  setupState: SetupState;
  /** Properties this module has been validated for. */
  validated: number;
  passed: number;
  warnings: number;
  errors: number;
  resultState: ResultState;
}

export interface ModuleGroup {
  id: 'main' | 'tenant';
  label: string;
  modules: ModuleOverview[];
}

export interface NextAction {
  title: string;
  hint: string;
  buttonLabel: string;
  link: string[];
}

export type WorkflowStep = 1 | 2 | 3;

/**
 * Read-only view of "where am I in the workflow" for the shell (sidebar, stepper) and the Home page.
 * It only derives state from the batch service — it never changes data or validation behaviour.
 */
@Injectable({ providedIn: 'root' })
export class WorkflowStatusService {
  private readonly batch = inject(PropertyBatchService);
  private readonly platform = inject(ValidationPlatformService);

  readonly propertyCount = computed(() => this.batch.properties().length);

  /**
   * The mandatory shared file (the Compliance Workbook) is loaded: at least one property exists and every property
   * has it. The Property Matrix is optional. Modules and results are only reachable when true.
   */
  readonly dataReady = computed(() => {
    const properties = this.batch.properties();
    if (properties.length === 0) {
      return false;
    }
    const complianceKey = buildingComplianceSlotKey();
    return properties.every((p) => !!p.uploads[complianceKey]);
  });

  readonly overview = computed<ModuleOverview[]>(() => {
    const properties = this.batch.properties();
    const results = this.batch.jobResults();
    return validationModulesForPlatform(this.platform.platformId()).map((m) => {
      let propertiesReady = 0;
      let validated = 0;
      let passed = 0;
      let warnings = 0;
      let errors = 0;
      for (const p of properties) {
        if (this.batch.computeModuleReadiness(p, m.id).canRun) {
          propertiesReady += 1;
        }
        const status = results[jobKey(p.id, m.id)]?.status;
        if (status === 'pass') {
          passed += 1;
        } else if (status === 'warning') {
          warnings += 1;
        } else if (status === 'error') {
          errors += 1;
        } else {
          continue;
        }
        validated += 1;
      }
      const total = properties.length;
      const setupState: SetupState =
        total === 0 || propertiesReady === 0 ? 'none' : propertiesReady === total ? 'ready' : 'partial';
      const resultState: ResultState =
        validated === 0 ? 'none' : errors > 0 ? 'error' : warnings > 0 ? 'warning' : 'pass';
      return {
        id: m.id,
        label: m.label,
        group: m.group === 'main' ? ('main' as const) : ('tenant' as const),
        propertyTotal: total,
        propertiesReady,
        setupState,
        validated,
        passed,
        warnings,
        errors,
        resultState,
      };
    });
  });

  readonly groups = computed<ModuleGroup[]>(() => {
    const all = this.overview();
    return [
      { id: 'main', label: 'Property & setup', modules: all.filter((m) => m.group === 'main') },
      { id: 'tenant', label: 'Tenant & financial', modules: all.filter((m) => m.group === 'tenant') },
    ];
  });

  readonly moduleCount = computed(() => this.overview().length);
  readonly modulesValidated = computed(() => this.overview().filter((m) => m.validated > 0).length);
  readonly modulesReady = computed(() => this.overview().filter((m) => m.setupState === 'ready').length);

  readonly totals = computed(() => {
    const properties = this.batch.properties();
    const results = this.batch.jobResults();
    const modules = this.overview();
    let passed = 0;
    let warnings = 0;
    let errors = 0;
    for (const p of properties) {
      for (const m of modules) {
        const r = results[jobKey(p.id, m.id)];
        if (r && (r.status === 'pass' || r.status === 'warning' || r.status === 'error')) {
          passed += r.passedChecks;
          warnings += r.warningChecks;
          errors += r.errorChecks;
        }
      }
    }
    return { passed, warnings, errors };
  });

  /** Module the user should open for step 2 (first one that still needs files, else the first). */
  readonly firstSetupModuleId = computed(() => {
    const modules = this.overview();
    return (modules.find((m) => m.setupState !== 'ready') ?? modules[0])?.id ?? 'property';
  });

  /**
   * Module to open when the user moves on from Data Setup (or clicks step 2): the first module that has not been
   * validated yet. A new project therefore lands on the first module (Property); a project with progress resumes
   * at the first incomplete one. When every module is validated it falls back to the first.
   */
  readonly nextModule = computed<{ id: string; label: string }>(() => {
    const modules = this.overview();
    const target = modules.find((m) => m.validated < m.propertyTotal || m.validated === 0) ?? modules[0];
    return { id: target?.id ?? 'property', label: target?.label ?? 'Property' };
  });

  /** Module the user should open for step 3 (the one validated last, else the first validated). */
  readonly resultsModuleId = computed<string | null>(() => {
    const validated = this.overview().filter((m) => m.validated > 0);
    if (validated.length === 0) {
      return null;
    }
    const last = this.batch.lastValidatedModuleId();
    return validated.find((m) => m.id === last)?.id ?? validated[0].id;
  });

  /** Step the data says the user is on (used when the route itself doesn't say). */
  readonly dataStep = computed<WorkflowStep>(() => {
    if (!this.dataReady()) {
      return 1;
    }
    return this.modulesValidated() === 0 ? 2 : 3;
  });

  readonly nextAction = computed<NextAction>(() => {
    if (!this.dataReady()) {
      return {
        title: 'Upload the shared files',
        hint: 'The Compliance Workbook is required once (the Property Matrix is optional). Properties are created from them automatically.',
        buttonLabel: 'Go to Data Setup',
        link: ['/validation/data-setup'],
      };
    }
    const modules = this.overview();
    const needsFiles = modules.find((m) => m.setupState !== 'ready' && m.validated === 0);
    if (needsFiles) {
      return {
        title: `Upload files for ${needsFiles.label}`,
        hint: `${needsFiles.propertiesReady} of ${needsFiles.propertyTotal} properties have every required file.`,
        buttonLabel: 'Open setup',
        link: ['/validation/setup', needsFiles.id],
      };
    }
    const toValidate = modules.find((m) => m.validated === 0);
    if (toValidate) {
      return {
        title: `Validate ${toValidate.label}`,
        hint: 'All required files are loaded. Run the validation to see the results.',
        buttonLabel: 'Go to validation',
        link: ['/validation/setup', toValidate.id],
      };
    }
    const failing = modules.find((m) => m.resultState === 'error') ?? modules.find((m) => m.resultState === 'warning');
    if (failing) {
      return {
        title: `Review ${failing.label} results`,
        hint: 'Some checks did not pass. Open the results grid to see what needs attention.',
        buttonLabel: 'Review results',
        link: ['/validation/results', failing.id],
      };
    }
    return {
      title: 'All modules validated',
      hint: 'Everything passed. Download the client validation report or export the workbooks.',
      buttonLabel: 'Open client report',
      link: ['/validation/results', 'client-validation-report'],
    };
  });

  setupTitle(m: ModuleOverview): string {
    if (m.propertyTotal === 0) {
      return 'No properties loaded yet';
    }
    return `Required files uploaded for ${m.propertiesReady} of ${m.propertyTotal} properties`;
  }

  resultTitle(m: ModuleOverview): string {
    if (m.validated === 0) {
      return 'Not validated yet';
    }
    const parts = [`${m.passed} passed`];
    if (m.warnings) {
      parts.push(`${m.warnings} with warnings`);
    }
    if (m.errors) {
      parts.push(`${m.errors} with errors`);
    }
    return `Validated for ${m.validated} of ${m.propertyTotal} properties: ${parts.join(', ')}`;
  }
}
