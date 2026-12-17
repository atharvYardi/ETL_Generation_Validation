import type { ValidationSeverity } from './validation.models';

/** User-facing module/job lifecycle (subset used in UI). */
export type ValidationJobStatus =
  | 'NOT_SELECTED'
  | 'READY'
  | 'BLOCKED'
  | 'QUEUED'
  | 'RUNNING'
  | 'PASSED'
  | 'WARNING'
  | 'FAILED'
  | 'NOT_RUN';

export type ModuleRunStatus = 'not_run' | 'running' | 'pass' | 'warning' | 'error' | 'skipped' | 'blocked';

export interface ValidationJob {
  propertyId: string;
  propertyName: string;
  moduleId: string;
  moduleLabel: string;
  status: ValidationJobStatus;
}

export interface PropertyFileSlot {
  slotKey: string;
  moduleId: string;
  label: string;
  sheet: 'Main_Filter' | 'Filter';
  row: number;
  col: 'D' | 'L';
  kind: 'file' | 'folder';
  required: boolean;
}

export interface UploadedFileMeta {
  file: File;
  virtualPath: string;
  parsed: boolean;
  valid: boolean;
  validationMessage?: string;
}

export interface ValidationProperty {
  id: string;
  name: string;
  code?: string;
  createdAt: number;
  selectedModuleIds: string[];
  uploads: Record<string, UploadedFileMeta | UploadedFileMeta[]>;
}

export interface PropertyReadiness {
  propertyId: string;
  requiredFiles: number;
  readyFiles: number;
  missingSlots: string[];
  canRun: boolean;
}

export interface RuleValidationResult {
  ruleId: string;
  ruleLabel: string;
  status: ValidationSeverity;
  message: string;
  sourceFile?: string;
  currentValue?: string;
  expectedValue?: string;
}

export interface ModuleValidationResult {
  moduleId: string;
  moduleLabel: string;
  status: ModuleRunStatus;
  messages: RuleValidationResult[];
  passedChecks: number;
  warningChecks: number;
  errorChecks: number;
  durationMs: number;
  ranAt?: Date;
}

export interface PropertyValidationResult {
  propertyId: string;
  propertyName: string;
  overallStatus: ModuleRunStatus;
  modules: ModuleValidationResult[];
  passedChecks: number;
  warningChecks: number;
  errorChecks: number;
}

export interface BatchValidationProgress {
  phase: 'idle' | 'preparing' | 'running' | 'complete';
  overallPercent: number;
  currentPropertyId?: string;
  currentModuleId?: string;
  currentJobKey?: string;
  propertyStatuses: Record<string, 'waiting' | 'running' | 'complete' | 'error'>;
  /** jobKey -> status */
  jobStatuses: Record<string, ValidationJobStatus>;
  jobsTotal: number;
  jobsCompleted: number;
}

export interface BatchValidationResult {
  batchId: string;
  startedAt: Date;
  completedAt: Date;
  properties: PropertyValidationResult[];
  totalChecks: number;
  passedChecks: number;
  warningChecks: number;
  errorChecks: number;
  blockedJobs: number;
  totalJobs: number;
  overallStatus: ModuleRunStatus;
}

export type ValidationToolTab = 'setup' | 'validation' | 'results';

export type ExportScope = 'module' | 'property' | 'batch' | 'view';
