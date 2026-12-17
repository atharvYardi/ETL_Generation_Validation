import {
  matchSourceVsVoyagerBuilding,
  overallRowMatchStatus,
  populateDistinctPropertyCodes,
} from '../services/macros/building-filter.macro';
import { refreshLeaseChargesValidationFormulas } from '../services/macros/lease-charges.macro';
import { refreshChargePrepayValidation } from '../services/macros/charge-prepay.macro';
import { refreshSecurityDepositValidation } from '../services/macros/sec-dep-filter.macro';
import {
  matchSourceVsVoyagerProperty,
  populatePropertyCodeKey,
  populatePropertySummary,
} from '../services/macros/property-filter.macro';
import { applyBostonPostResidentValidationFormulas } from '../services/macros/resident-bostonpost-validation.helpers';
import { applyResidentValidationFormulas } from '../services/macros/resident-validation.helpers';
import { applyRoommateFormulas } from '../services/macros/roommate-validation.helpers';
import { compareUnitSourceVsVoyager } from '../services/macros/unit-filter.macro';
import { refreshUnitTypeValidationFormulas } from '../services/macros/unit-type.macro';
import type { WorkbookRuntime } from '../services/workbook-runtime';
import { colLetterToIndex, cleanTrim } from './excel-common';
import { REALPAGE_MODULE_SHEET_LAYOUTS } from './module-sheet-layouts';
import { MATCH_GREEN, MATCH_RED } from './macro-colors';
import { moduleSheetHasData } from './sheet-data.utils';

/** Re-run validation match logic after the user edits Source/Voyager cells on the results grid. */
export function recalcModuleResultsAfterEdit(runtime: WorkbookRuntime, moduleId: string): void {
  switch (moduleId) {
    case 'building':
      matchSourceVsVoyagerBuilding(runtime);
      overallRowMatchStatus(runtime);
      populateDistinctPropertyCodes(runtime);
      break;
    case 'property':
      populatePropertyCodeKey(runtime);
      matchSourceVsVoyagerProperty(runtime);
      populatePropertySummary(runtime);
      break;
    case 'unit': {
      const ws = runtime.tryGetSheet('Unit');
      if (ws) {
        compareUnitSourceVsVoyager(ws);
      }
      break;
    }
    case 'unit-type':
      refreshUnitTypeValidationFormulas(runtime);
      break;
    case 'resident': {
      const ws = runtime.tryGetSheet('Resident');
      if (ws) {
        if (runtime.platformId === 'bostonpost') {
          applyBostonPostResidentValidationFormulas(runtime, ws);
        } else {
          // Keep the side-by-side row layout after an edit (don't re-sort source and Voyager apart).
          applyResidentValidationFormulas(runtime, ws, { sortSides: false });
        }
      }
      break;
    }
    case 'roommate': {
      const ws = runtime.tryGetSheet('Roommate');
      if (ws) {
        const lastRowSource = ws.lastUsedRowInCol(colLetterToIndex('H'));
        const lastRowVoyOut = ws.lastUsedRowInCol(colLetterToIndex('N'));
        if (lastRowSource >= 7 || lastRowVoyOut >= 7) {
          applyRoommateFormulas(runtime, ws, lastRowSource, lastRowVoyOut);
        }
      }
      break;
    }
    case 'lease-charges':
      refreshLeaseChargesValidationFormulas(runtime);
      break;
    case 'security-deposit':
      refreshSecurityDepositValidation(runtime);
      break;
    case 'charge-prepay':
      refreshChargePrepayValidation(runtime);
      break;
    default:
      refreshValidationBooleanInteriors(runtime, moduleId);
      break;
  }
}

/**
 * Keep TRUE/FALSE (and match columns) consistent on every module that already has result data
 * on this workbook — e.g. after an edit on Building, Unit formulas/interiors refresh too.
 */
export function recalcAllModulesAfterEdit(runtime: WorkbookRuntime, primaryModuleId: string): void {
  recalcModuleResultsAfterEdit(runtime, primaryModuleId);

  for (const layout of REALPAGE_MODULE_SHEET_LAYOUTS) {
    if (layout.moduleId === primaryModuleId) {
      continue;
    }
    const ws = runtime.tryGetSheet(layout.sheetName);
    if (!ws || !moduleSheetHasData(ws, layout.moduleId)) {
      continue;
    }
    recalcModuleResultsAfterEdit(runtime, layout.moduleId);
  }
}

function refreshValidationBooleanInteriors(runtime: WorkbookRuntime, moduleId: string): void {
  const layout = REALPAGE_MODULE_SHEET_LAYOUTS.find((l) => l.moduleId === moduleId);
  if (!layout) {
    return;
  }
  const ws = runtime.tryGetSheet(layout.sheetName);
  if (!ws) {
    return;
  }

  const lastRow = Math.max(ws.lastUsedRowInCol(1), 7);
  for (let r = 7; r <= lastRow; r++) {
    for (const section of layout.sections) {
      if (section.kind !== 'validation') {
        continue;
      }
      const start = colLetterToIndex(section.startCol);
      const end = colLetterToIndex(section.endCol);
      for (let c = start; c <= end; c++) {
        const header = String(ws.get(6, c) ?? '').trim().toLowerCase();
        const raw = ws.get(r, c);
        const text = cleanTrim(String(raw ?? '')).toUpperCase();
        const isBool =
          text === 'TRUE' ||
          text === 'FALSE' ||
          text === 'YES' ||
          text === 'NO' ||
          raw === true ||
          raw === false;
        if (!isBool && header !== 'match') {
          continue;
        }
        const pass = raw === true || text === 'TRUE' || text === 'YES';
        const fail = raw === false || text === 'FALSE' || text === 'NO';
        if (pass) {
          ws.setInterior(r, c, MATCH_GREEN);
        } else if (fail) {
          ws.setInterior(r, c, MATCH_RED);
        }
      }
    }
  }
}
