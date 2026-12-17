import { ValidationModuleDefinition, validationModulesForPlatform } from '../models/module-definitions';
import type { ValidationPlatformId } from '../models/validation-platform.models';
import type { PropertyFileSlot } from '../models/property-batch.models';

const FOLDER_MODULES: Partial<
  Record<string, { row: number; col: 'D' | 'L'; label: string; sheet: 'Main_Filter' | 'Filter' }[]>
> = {
  property: [{ sheet: 'Main_Filter', row: 5, col: 'D', label: 'Property Matrix Folder' }],
  building: [{ sheet: 'Main_Filter', row: 8, col: 'D', label: 'Compliance Workbook Folder' }],
  'unit-type': [
    { sheet: 'Main_Filter', row: 11, col: 'D', label: 'Property Matrix Folder' },
    { sheet: 'Main_Filter', row: 14, col: 'D', label: 'Compliance Workbook Folder' },
  ],
};

function slotKey(moduleId: string, sheet: string, row: number, col: string): string {
  return `${moduleId}:${sheet}:${row}${col}`;
}

export function getModuleDefinition(
  moduleId: string,
  platformId: ValidationPlatformId = 'realpage',
): ValidationModuleDefinition | undefined {
  return validationModulesForPlatform(platformId).find((m) => m.id === moduleId);
}

export function getAllModuleIds(platformId: ValidationPlatformId = 'realpage'): string[] {
  return validationModulesForPlatform(platformId).map((m) => m.id);
}

export function getFileSlotsForModules(
  moduleIds: string[],
  platformId: ValidationPlatformId = 'realpage',
): PropertyFileSlot[] {
  const slots: PropertyFileSlot[] = [];
  const seen = new Set<string>();

  for (const moduleId of moduleIds) {
    const mod = getModuleDefinition(moduleId, platformId);
    if (!mod) {
      continue;
    }

    const folderExtras = FOLDER_MODULES[moduleId] ?? [];
    for (const folder of folderExtras) {
      const key = slotKey(moduleId, folder.sheet, folder.row, folder.col);
      if (!seen.has(key)) {
        seen.add(key);
        slots.push({
          slotKey: key,
          moduleId,
          label: folder.label,
          sheet: folder.sheet,
          row: folder.row,
          col: folder.col,
          kind: 'folder',
          required: true,
        });
      }
    }

    const mainKey = slotKey(moduleId, mod.sheet, mod.sourceRow, mod.sourceCol);
    if (!seen.has(mainKey) && !folderExtras.some((f) => f.row === mod.sourceRow && f.col === mod.sourceCol)) {
      seen.add(mainKey);
      slots.push({
        slotKey: mainKey,
        moduleId,
        label: mod.sourceLabel,
        sheet: mod.sheet,
        row: mod.sourceRow,
        col: mod.sourceCol,
        kind: folderExtras.length && mod.sourceLabel.toLowerCase().includes('folder') ? 'folder' : 'file',
        required: true,
      });
    }

    const voyKey = slotKey(moduleId, mod.sheet, mod.voyagerRow, mod.voyagerCol);
    if (!seen.has(voyKey)) {
      seen.add(voyKey);
      slots.push({
        slotKey: voyKey,
        moduleId,
        label: mod.voyagerLabel,
        sheet: mod.sheet,
        row: mod.voyagerRow,
        col: mod.voyagerCol,
        kind: 'file',
        required: true,
      });
    }

    for (const extra of mod.extraSources ?? []) {
      const extraKey = slotKey(moduleId, mod.sheet, extra.row, extra.col);
      if (!seen.has(extraKey)) {
        seen.add(extraKey);
        slots.push({
          slotKey: extraKey,
          moduleId,
          label: extra.label,
          sheet: mod.sheet,
          row: extra.row,
          col: extra.col,
          kind: 'file',
          required: !extra.optional,
        });
      }
    }
  }

  return slots;
}

export function getFileSlotsForModule(moduleId: string, platformId: ValidationPlatformId = 'realpage'): PropertyFileSlot[] {
  return getFileSlotsForModules([moduleId], platformId);
}

/** Matrix / compliance folder slots only (batch multi-property upload flow). */
export function getMatrixComplianceFolderSlots(
  moduleId: string,
  platformId: ValidationPlatformId = 'realpage',
): PropertyFileSlot[] {
  return getFileSlotsForModule(moduleId, platformId).filter((s) => s.kind === 'folder');
}

/** Source-side uploads (column D) — matrix, compliance folders, and compliance files; excludes Voyager (L). */
export function getBatchSourceUploadSlots(
  moduleId: string,
  platformId: ValidationPlatformId = 'realpage',
): PropertyFileSlot[] {
  return getFileSlotsForModule(moduleId, platformId).filter((s) => s.col === 'D');
}

function labelIsMatrix(label: string): boolean {
  return label.toLowerCase().includes('matrix');
}

function labelIsCompliance(label: string): boolean {
  const l = label.toLowerCase();
  return l.includes('compliance') || l.includes('complaince');
}

/** Matrix / compliance from Setup step 1 — not re-uploaded per module. */
export function isMatrixOrComplianceSlot(slot: PropertyFileSlot): boolean {
  return labelIsMatrix(slot.label) || labelIsCompliance(slot.label);
}

/** Voyager and source reports required for this module (excludes shared matrix/compliance). */
export function getBatchModuleReportSlots(
  moduleId: string,
  platformId: ValidationPlatformId = 'realpage',
): PropertyFileSlot[] {
  return getFileSlotsForModule(moduleId, platformId).filter((s) => !isMatrixOrComplianceSlot(s));
}

/**
 * The Property Matrix is optional in Data Setup. Only the Property module needs it, because it is that module's
 * source data (name, address, city, state, ZIP are compared with the Voyager report). Unit Type uses it only for the
 * property name in a blank description, so it runs without it; every other module works from the Compliance Workbook
 * and its own reports.
 */
export function moduleNeedsMatrix(moduleId: string): boolean {
  return moduleId === 'property';
}

export function propertyMatrixSlotKey(moduleId = 'property'): string {
  return slotKey(moduleId, 'Main_Filter', 5, 'D');
}

export function buildingComplianceSlotKey(moduleId = 'building'): string {
  return slotKey(moduleId, 'Main_Filter', 8, 'D');
}

/** Batch validation (Real Page only today) uses Real Page slot layout. */
export function getRealPageFileSlotsForModule(moduleId: string): PropertyFileSlot[] {
  return getFileSlotsForModules([moduleId], 'realpage');
}
