import { Injectable } from '@angular/core';
import { colLetterToIndex } from '../utils/excel-common';
import { WorkbookRuntime } from './workbook-runtime';
import { pullBuildingDataFromFolder, clearBuildingAllData, clearBuildingFilterData } from './macros/building-filter.macro';
import {
  pullPropertyDataFromFolder,
  clearPropertyAllData,
  clearPropertyFilterData,
} from './macros/property-filter.macro';
import {
  runUnitTypeValidation,
  clearUnitTypeFilterData,
  clearUnitTypeValidation,
} from './macros/unit-type.macro';
import { pullUnitDataFromFilterFile, clearUnitAllData, clearUnitFilterData } from './macros/unit-filter.macro';
import { runResidentValidation, clearResidentValidation, clearResidentFilterData } from './macros/resident.macro';
import { runRoommateValidation, clearRoommateValidation, clearRoommateFilterData } from './macros/roommate.macro';
import {
  runLeaseChargesValidation,
  clearLeaseChargesValidation,
  clearLcFilterData,
} from './macros/lease-charges.macro';
import {
  importChargeAndPrepay,
  clearChargePrepayData,
  clearChrgPrepayFilterData,
} from './macros/charge-prepay.macro';
import { pullSecurityDepositFromReport, clearSecdepAllData, clearSecDepFilterData } from './macros/sec-dep-filter.macro';
import {
  exportFlagsFromModuleIds,
  exportSelectedSheetsFilter,
  exportSelectedSheetsMain,
  exportSelectedWorkbook,
  type FilterExportSelectedFlags,
  type MainExportSelectedFlags,
  type ExportSelectedSheetsResult,
} from './macros/export-source-sheets.macro';

const COL_AA = colLetterToIndex('AA');

function isAaFlagTrue(runtime: WorkbookRuntime, sheetName: string, row: number): boolean {
  const ws = runtime.getSheet(sheetName);
  const v = ws.get(row, COL_AA);
  return v === true || v === 'TRUE' || v === 'True' || v === 1;
}

function filterFlagsFromSheet(runtime: WorkbookRuntime): FilterExportSelectedFlags {
  return {
    unit: isAaFlagTrue(runtime, 'Filter', 8),
    resident: isAaFlagTrue(runtime, 'Filter', 11),
    roommate: isAaFlagTrue(runtime, 'Filter', 17),
    leaseCharges: isAaFlagTrue(runtime, 'Filter', 20),
    secDep: isAaFlagTrue(runtime, 'Filter', 26),
    chargePrepay: isAaFlagTrue(runtime, 'Filter', 29),
  };
}

function mainFlagsFromSheet(runtime: WorkbookRuntime): MainExportSelectedFlags {
  return {
    property: isAaFlagTrue(runtime, 'Main_Filter', 5),
    building: isAaFlagTrue(runtime, 'Main_Filter', 8),
    unitType: isAaFlagTrue(runtime, 'Main_Filter', 11),
  };
}

@Injectable({ providedIn: 'root' })
export class ValidationOrchestratorService {
  async validateTemplates(runtime: WorkbookRuntime): Promise<void> {
    if (isAaFlagTrue(runtime, 'Filter', 8)) {
      await pullUnitDataFromFilterFile(runtime);
    }
    if (isAaFlagTrue(runtime, 'Filter', 11)) {
      runResidentValidation(runtime);
    }
    if (isAaFlagTrue(runtime, 'Filter', 17)) {
      runRoommateValidation(runtime);
    }
    if (isAaFlagTrue(runtime, 'Filter', 20)) {
      runLeaseChargesValidation(runtime);
    }
    if (isAaFlagTrue(runtime, 'Filter', 26)) {
      await pullSecurityDepositFromReport(runtime);
    }
    if (isAaFlagTrue(runtime, 'Filter', 29)) {
      importChargeAndPrepay(runtime);
    }
  }

  validateTemplatesMain(runtime: WorkbookRuntime): void {
    if (isAaFlagTrue(runtime, 'Main_Filter', 11)) {
      runUnitTypeValidation(runtime);
    }
    if (isAaFlagTrue(runtime, 'Main_Filter', 8)) {
      pullBuildingDataFromFolder(runtime);
    }
    if (isAaFlagTrue(runtime, 'Main_Filter', 5)) {
      pullPropertyDataFromFolder(runtime);
    }
  }

  /** Run one validation macro (Setup sidebar — independent per module). */
  async validateSingleModule(runtime: WorkbookRuntime, moduleId: string): Promise<void> {
    switch (moduleId) {
      case 'property':
        pullPropertyDataFromFolder(runtime);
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
        runtime.userMessage(`Unknown validation module: ${moduleId}`, 'exclamation');
    }
  }

  clearFilterForModule(runtime: WorkbookRuntime, moduleId: string): void {
    switch (moduleId) {
      case 'property':
        clearPropertyFilterData(runtime);
        break;
      case 'building':
        clearBuildingFilterData(runtime);
        break;
      case 'unit-type':
        clearUnitTypeFilterData(runtime);
        break;
      case 'unit':
        clearUnitFilterData(runtime);
        break;
      case 'resident':
        clearResidentFilterData(runtime);
        break;
      case 'roommate':
        clearRoommateFilterData(runtime);
        break;
      case 'lease-charges':
        clearLcFilterData(runtime);
        break;
      case 'security-deposit':
        clearSecDepFilterData(runtime);
        break;
      case 'charge-prepay':
        clearChrgPrepayFilterData(runtime);
        break;
    }
  }

  clearDataForModule(runtime: WorkbookRuntime, moduleId: string): void {
    switch (moduleId) {
      case 'property':
        clearPropertyAllData(runtime, false);
        break;
      case 'building':
        clearBuildingAllData(runtime, false);
        break;
      case 'unit-type':
        clearUnitTypeValidation(runtime, false);
        break;
      case 'unit':
        clearUnitAllData(runtime);
        break;
      case 'resident':
        clearResidentValidation(runtime, false);
        break;
      case 'roommate':
        clearRoommateValidation(runtime, false);
        break;
      case 'lease-charges':
        clearLeaseChargesValidation(runtime, false);
        break;
      case 'security-deposit':
        clearSecdepAllData(runtime, false);
        break;
      case 'charge-prepay':
        clearChargePrepayData(runtime);
        break;
    }
  }

  clearFilters(runtime: WorkbookRuntime): void {
    if (isAaFlagTrue(runtime, 'Filter', 8)) {
      clearUnitFilterData(runtime);
    }
    if (isAaFlagTrue(runtime, 'Filter', 11)) {
      clearResidentFilterData(runtime);
    }
    if (isAaFlagTrue(runtime, 'Filter', 17)) {
      clearRoommateFilterData(runtime);
    }
    if (isAaFlagTrue(runtime, 'Filter', 20)) {
      clearLcFilterData(runtime);
    }
    if (isAaFlagTrue(runtime, 'Filter', 26)) {
      clearSecDepFilterData(runtime);
    }
    if (isAaFlagTrue(runtime, 'Filter', 29)) {
      clearChrgPrepayFilterData(runtime);
    }
  }

  clearFiltersMain(runtime: WorkbookRuntime): void {
    if (isAaFlagTrue(runtime, 'Main_Filter', 5)) {
      clearPropertyFilterData(runtime);
    }
    if (isAaFlagTrue(runtime, 'Main_Filter', 11)) {
      clearUnitTypeFilterData(runtime);
    }
    if (isAaFlagTrue(runtime, 'Main_Filter', 8)) {
      clearBuildingFilterData(runtime);
    }
  }

  clearData(runtime: WorkbookRuntime): void {
    if (isAaFlagTrue(runtime, 'Filter', 8)) {
      clearUnitAllData(runtime);
    }
    if (isAaFlagTrue(runtime, 'Filter', 11)) {
      clearResidentValidation(runtime, false);
    }
    if (isAaFlagTrue(runtime, 'Filter', 17)) {
      clearRoommateValidation(runtime, false);
    }
    if (isAaFlagTrue(runtime, 'Filter', 20)) {
      clearLeaseChargesValidation(runtime, false);
    }
    if (isAaFlagTrue(runtime, 'Filter', 26)) {
      clearSecdepAllData(runtime, false);
    }
    if (isAaFlagTrue(runtime, 'Filter', 29)) {
      clearChargePrepayData(runtime);
    }
    runtime.notify('All selected validation sheets have been cleared.', 'info');
  }

  clearDataMain(runtime: WorkbookRuntime): void {
    if (isAaFlagTrue(runtime, 'Main_Filter', 11)) {
      clearUnitTypeValidation(runtime, false);
    }
    if (isAaFlagTrue(runtime, 'Main_Filter', 8)) {
      clearBuildingAllData(runtime, false);
    }
    if (isAaFlagTrue(runtime, 'Main_Filter', 5)) {
      clearPropertyAllData(runtime, false);
    }
    runtime.notify('All selected validation sheets have been cleared.', 'info');
  }

  async exportSelectedSheets(runtime: WorkbookRuntime): Promise<ExportSelectedSheetsResult> {
    const flags = filterFlagsFromSheet(runtime);
    const result = await exportSelectedSheetsFilter(runtime, flags);
    if (result.ok) {
      runtime.notify('Export completed successfully!', 'info');
    } else {
      runtime.userMessage(result.message, 'exclamation');
    }
    return result;
  }

  async exportSelectedSheetsMain(runtime: WorkbookRuntime): Promise<ExportSelectedSheetsResult> {
    const flags = mainFlagsFromSheet(runtime);
    const result = await exportSelectedSheetsMain(runtime, flags);
    if (result.ok) {
      runtime.notify('Export completed successfully!', 'info');
    } else {
      runtime.userMessage(result.message, 'exclamation');
    }
    return result;
  }

  /** Export validation + source sheets for the given modules (batch / re-export after run). */
  exportForModuleIds(
    runtime: WorkbookRuntime,
    moduleIds: string[],
    sharedCache?: import('../utils/excel-export').OriginalCache,
  ): Promise<ExportSelectedSheetsResult> {
    const { main, filter } = exportFlagsFromModuleIds(moduleIds);
    return exportSelectedWorkbook(runtime, main, filter, sharedCache);
  }

  async exportAllSelectedSheets(runtime: WorkbookRuntime): Promise<ExportSelectedSheetsResult> {
    const main = mainFlagsFromSheet(runtime);
    const filter = filterFlagsFromSheet(runtime);
    const result = await exportSelectedWorkbook(runtime, main, filter);
    if (result.ok) {
      runtime.notify('Export completed successfully!', 'info');
    } else {
      runtime.userMessage(result.message, 'exclamation');
    }
    return result;
  }
}
