import { Injectable, inject } from '@angular/core';
import { ResultAggregatorService } from './result-aggregator.service';
import { WorkbookRuntime } from './workbook-runtime';
import { BrowserFileSystemBridge } from './browser-file-system-bridge';
import { getModuleDefinition } from './module-slot.registry';
import { ValidationPlatformService } from './validation-platform.service';
import type {
  ModuleValidationResult,
  PropertyValidationResult,
  RuleValidationResult,
  ValidationProperty,
} from '../models/property-batch.models';
import { RuntimeFactoryService } from './runtime-factory.service';
import { pullUnitDataFromFilterFile } from './macros/unit-filter.macro';
import { pullSecurityDepositFromReport } from './macros/sec-dep-filter.macro';
import { runResidentValidation } from './macros/resident.macro';
import { runRoommateValidation } from './macros/roommate.macro';
import { runLeaseChargesValidation } from './macros/lease-charges.macro';
import { importChargeAndPrepay } from './macros/charge-prepay.macro';
import {
  pullPropertyDataFromFolder,
  pullPropertyDataFromSecondFile,
} from './macros/property-filter.macro';
import { pullBuildingDataFromFolder } from './macros/building-filter.macro';
import { runUnitTypeValidation } from './macros/unit-type.macro';

@Injectable({ providedIn: 'root' })
export class ValidationEngineService {
  private readonly aggregator = inject(ResultAggregatorService);
  private readonly runtimeFactory = inject(RuntimeFactoryService);
  private readonly platformService = inject(ValidationPlatformService);

  async runSingleModule(
    runtime: WorkbookRuntime,
    property: ValidationProperty,
    moduleId: string,
  ): Promise<ModuleValidationResult> {
    const mod = getModuleDefinition(moduleId, this.platformService.platformId());
    const label = mod?.label ?? moduleId;
    const messages: RuleValidationResult[] = [];
    const started = performance.now();

    const captureRuntime = this.wrapRuntime(runtime, moduleId, messages);
    this.setModuleFlag(captureRuntime, moduleId, true);

    try {
      await this.executeModule(captureRuntime, moduleId);
    } catch (e) {
      messages.push({
        ruleId: `${moduleId}-exception`,
        ruleLabel: 'Execution error',
        status: 'error',
        message: e instanceof Error ? e.message : String(e),
      });
    } finally {
      this.setModuleFlag(captureRuntime, moduleId, false);
    }

    const scraped = this.aggregator.scrapeModuleResults(captureRuntime, moduleId, messages);
    return {
      moduleId,
      moduleLabel: label,
      durationMs: Math.round(performance.now() - started),
      ...scraped,
    };
  }

  /** Runs exactly one module for one property (isolated job). */
  async runJob(
    property: ValidationProperty,
    moduleId: string,
    fs: BrowserFileSystemBridge,
  ): Promise<ModuleValidationResult> {
    const runtime = await this.runtimeFactory.createRuntimeForProperty(property, fs, {
      activeModuleIds: [moduleId],
    });
    const result = await this.runSingleModule(runtime, property, moduleId);
    return { ...result, ranAt: new Date() };
  }

  private wrapRuntime(
    runtime: WorkbookRuntime,
    moduleId: string,
    messages: RuleValidationResult[],
  ): WorkbookRuntime {
    const originalNotify = runtime.notify.bind(runtime);
    runtime.notify = (message, severity = 'info') => {
      if (severity !== 'info') {
        messages.push(this.aggregator.messageFromNotify(severity, message, moduleId));
      }
      originalNotify(message, severity);
    };
    return runtime;
  }

  private setModuleFlag(runtime: WorkbookRuntime, moduleId: string, enabled: boolean): void {
    const mod = getModuleDefinition(moduleId, this.platformService.platformId());
    if (!mod) {
      return;
    }
    runtime.getSheet(mod.sheet).setCol(mod.enableRow, 'AA', enabled);
  }

  private async executeModule(runtime: WorkbookRuntime, moduleId: string): Promise<void> {
    switch (moduleId) {
      case 'property':
        pullPropertyDataFromFolder(runtime);
        pullPropertyDataFromSecondFile(runtime);
        break;
      case 'building':
        pullBuildingDataFromFolder(runtime);
        break;
      case 'unit-type':
        runUnitTypeValidation(runtime);
        break;
      case 'unit':
        await pullUnitDataFromFilterFile(runtime);
        break;
      case 'resident':
        runResidentValidation(runtime);
        break;
      case 'roommate':
        runRoommateValidation(runtime);
        break;
      case 'lease-charges':
        runLeaseChargesValidation(runtime);
        break;
      case 'security-deposit':
        await pullSecurityDepositFromReport(runtime);
        break;
      case 'charge-prepay':
        importChargeAndPrepay(runtime);
        break;
      default:
        throw new Error(`Unknown module: ${moduleId}`);
    }
  }
}
