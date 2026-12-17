import { Injectable } from '@angular/core';
import { colLetterToIndex, cleanTrim } from '../utils/excel-common';
import { WorksheetAdapter } from '../utils/worksheet-adapter';
import type {
  BatchValidationResult,
  ModuleRunStatus,
  ModuleValidationResult,
  PropertyValidationResult,
  RuleValidationResult,
} from '../models/property-batch.models';
import type { ValidationSeverity } from '../models/validation.models';
import { getModuleDefinition } from './module-slot.registry';
import { WorkbookRuntime } from './workbook-runtime';

const MODULE_SHEETS: Record<string, string> = {
  property: 'Property',
  building: 'Building',
  'unit-type': 'Unit Type',
  unit: 'Unit',
  resident: 'Resident',
  roommate: 'Roommate',
  'lease-charges': 'Lease Charges',
  'security-deposit': 'Security Deposit',
  'charge-prepay': 'Charge & Prepay',
};

@Injectable({ providedIn: 'root' })
export class ResultAggregatorService {
  scrapeModuleResults(
    runtime: WorkbookRuntime,
    moduleId: string,
    capturedMessages: RuleValidationResult[],
  ): Omit<ModuleValidationResult, 'moduleId' | 'moduleLabel' | 'durationMs'> {
    const mod = getModuleDefinition(moduleId);
    const sheetName = MODULE_SHEETS[moduleId];
    let passed = 0;
    let warnings = 0;
    let errors = capturedMessages.filter((m) => m.status === 'error').length;
    let warningsFromMsg = capturedMessages.filter((m) => m.status === 'warning').length;
    warnings += warningsFromMsg;

    if (sheetName && runtime.hasSheet(sheetName)) {
      const ws = runtime.getSheet(sheetName);
      const scraped = this.scrapeSheet(ws, moduleId);
      passed += scraped.passed;
      warnings += scraped.warnings;
      errors += scraped.errors;
    }

    const status = this.moduleStatusFromCounts(errors, warnings, passed, capturedMessages.length);
    return {
      status,
      messages: capturedMessages,
      passedChecks: passed,
      warningChecks: warnings,
      errorChecks: errors,
    };
  }

  aggregateProperty(modules: ModuleValidationResult[]): PropertyValidationResult['overallStatus'] {
    if (modules.some((m) => m.status === 'error')) {
      return 'error';
    }
    if (modules.some((m) => m.status === 'warning')) {
      return 'warning';
    }
    if (modules.every((m) => m.status === 'pass' || m.status === 'skipped')) {
      return 'pass';
    }
    return 'not_run';
  }

  aggregateBatch(properties: PropertyValidationResult[]): BatchValidationResult['overallStatus'] {
    if (properties.some((p) => p.overallStatus === 'error')) {
      return 'error';
    }
    if (properties.some((p) => p.overallStatus === 'warning')) {
      return 'warning';
    }
    return 'pass';
  }

  buildBatchSummary(
    batchId: string,
    startedAt: Date,
    completedAt: Date,
    properties: PropertyValidationResult[],
  ): BatchValidationResult {
    const totalChecks = properties.reduce(
      (s, p) => s + p.passedChecks + p.warningChecks + p.errorChecks,
      0,
    );
    const passedChecks = properties.reduce((s, p) => s + p.passedChecks, 0);
    const warningChecks = properties.reduce((s, p) => s + p.warningChecks, 0);
    const errorChecks = properties.reduce((s, p) => s + p.errorChecks, 0);
    const totalJobs = properties.reduce((s, p) => s + p.modules.length, 0);
    return {
      batchId,
      startedAt,
      completedAt,
      properties,
      totalChecks,
      passedChecks,
      warningChecks,
      errorChecks,
      blockedJobs: 0,
      totalJobs,
      overallStatus: this.aggregateBatch(properties),
    };
  }

  private scrapeSheet(
    ws: WorksheetAdapter,
    moduleId: string,
  ): { passed: number; warnings: number; errors: number } {
    let passed = 0;
    let warnings = 0;
    let errors = 0;

    if (moduleId === 'charge-prepay') {
      return this.scrapeChargePrepay(ws);
    }

    const scanCols =
      moduleId === 'property'
        ? ['H']
        : moduleId === 'building'
          ? ['AE']
        : moduleId === 'unit-type'
          ? ['A', 'B', 'C']
          : ['B', 'C', 'D', 'E', 'F', 'G', 'H'];

    const startRow = 7;
    const lastRow = Math.max(ws.lastUsedRowInCol(1), startRow);
    for (let r = startRow; r <= lastRow; r++) {
      for (const col of scanCols) {
        const v = cleanTrim(String(ws.getCol(r, col) ?? '')).toUpperCase();
        if (v === 'YES' || v === 'TRUE' || v === 'PASS') {
          passed += 1;
        } else if (v === 'NO' || v === 'FALSE' || v === 'ERROR' || v === 'FAIL') {
          errors += 1;
        } else if (v === 'WARNING' || v === 'WARN') {
          warnings += 1;
        }
      }
    }

    return { passed, warnings, errors };
  }

  /**
   * Charge & Prepay: one discrepancy per source row with any FALSE check (Tenant / Charge / Amount)
   * plus one per Voyager row that has no source record (remark in column R) — so the count equals
   * the rows a reviewer sees flagged, not the number of FALSE cells.
   */
  private scrapeChargePrepay(ws: WorksheetAdapter): { passed: number; warnings: number; errors: number } {
    const startRow = 7;
    const lastRow = Math.max(ws.lastUsedRowInCol(8), ws.lastUsedRowInCol(13), ws.lastUsedRowInCol(1), startRow);
    let passed = 0;
    let errors = 0;
    for (let r = startRow; r <= lastRow; r++) {
      if (cleanTrim(String(ws.get(r, 8) ?? '')) !== '') {
        const ok = [3, 4, 5].every((c) => {
          const v = cleanTrim(String(ws.get(r, c) ?? '')).toUpperCase();
          return v === 'TRUE' || v === 'YES';
        });
        if (ok) {
          passed += 1;
        } else {
          errors += 1;
        }
      }
      if (cleanTrim(String(ws.get(r, 18) ?? '')) !== '') {
        errors += 1;
      }
    }
    return { passed, warnings: 0, errors };
  }

  private moduleStatusFromCounts(
    errors: number,
    warnings: number,
    passed: number,
    messageCount: number,
  ): ModuleRunStatus {
    if (errors > 0) {
      return 'error';
    }
    if (warnings > 0) {
      return 'warning';
    }
    if (passed > 0 || messageCount === 0) {
      return 'pass';
    }
    return 'not_run';
  }

  messageFromNotify(severity: ValidationSeverity, message: string, moduleId: string): RuleValidationResult {
    return {
      ruleId: `${moduleId}-runtime`,
      ruleLabel: 'Validation message',
      status: severity === 'info' ? 'pass' : severity,
      message,
    };
  }
}
