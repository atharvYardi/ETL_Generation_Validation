export type ValidationSeverity = 'pass' | 'warning' | 'error' | 'info';

export interface ValidationMessage {
  severity: ValidationSeverity;
  ruleId?: string;
  message: string;
  field?: string;
  value?: string;
}

export interface ValidationModuleKey {
  id: string;
  label: string;
  group: 'main' | 'tenant';
  filterRow: number;
  enableColumn: string;
}

export interface FilterFileSlot {
  id: string;
  label: string;
  row: number;
  sourceColumn: 'D' | 'L';
  accept: string;
  required: boolean;
}

export interface ToolRunResult {
  moduleId: string;
  success: boolean;
  messages: ValidationMessage[];
  durationMs: number;
}

export interface ToolResult {
  startedAt: Date;
  completedAt: Date;
  modules: ToolRunResult[];
  messages: ValidationMessage[];
}

export interface WorkbookUploadSet {
  [slotId: string]: File | null;
}
