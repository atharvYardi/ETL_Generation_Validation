import { Injectable, inject } from '@angular/core';
import { WorkbookTemplateService } from './workbook-template.service';
import { WorkbookRuntime } from './workbook-runtime';
import { BrowserFileSystemBridge } from './browser-file-system-bridge';
import { getFileSlotsForModules } from './module-slot.registry';
import type { UploadedFileMeta, ValidationProperty } from '../models/property-batch.models';
import { WorksheetAdapter } from '../utils/worksheet-adapter';
import { cleanTrim, colLetterToIndex } from '../utils/excel-common';
import { validationModulesForPlatform } from '../models/module-definitions';
import type { ValidationPlatformId } from '../models/validation-platform.models';
import { ValidationPlatformService } from './validation-platform.service';

@Injectable({ providedIn: 'root' })
export class RuntimeFactoryService {
  private readonly templateService = inject(WorkbookTemplateService);
  private readonly platformService = inject(ValidationPlatformService);

  async createRuntimeForProperty(
    property: ValidationProperty,
    fs: BrowserFileSystemBridge,
    options?: { activeModuleIds?: string[]; platformId?: ValidationPlatformId },
  ): Promise<WorkbookRuntime> {
    const platformId = options?.platformId ?? this.platformService.platformId();
    const moduleDefs = validationModulesForPlatform(platformId);
    const activeModuleIds = options?.activeModuleIds ?? property.selectedModuleIds;
    const template = await this.templateService.loadTemplateSheets(platformId);
    const sheetMap: Record<string, WorksheetAdapter> = {};
    for (const [name, ws] of template) {
      sheetMap[name] = WorksheetAdapter.fromMatrix(name, ws.toMatrix());
    }

    const uploadRegistry = new Map<string, File>();
    const slots = getFileSlotsForModules(activeModuleIds, platformId);

    for (const slot of slots) {
      const upload = property.uploads[slot.slotKey];
      if (!upload) {
        continue;
      }
      const ws = sheetMap[slot.sheet];
      if (slot.kind === 'folder') {
        const folderPath = `virtual/${property.id}/${slot.sheet}/${slot.col}${slot.row}/`;
        const files = upload as UploadedFileMeta[];
        await fs.registerFilesInFolder(
          folderPath,
          files.filter((f) => f.valid).map((f) => f.file),
        );
        ws.setCol(slot.row, slot.col, folderPath);
      } else {
        const meta = upload as UploadedFileMeta;
        if (!meta.valid) {
          continue;
        }
        const virtualPath = `virtual/${property.id}/${slot.sheet}/${slot.col}${slot.row}/${meta.file.name}`;
        await fs.registerFile(virtualPath, meta.file);
        ws.setCol(slot.row, slot.col, virtualPath);
        uploadRegistry.set(virtualPath, meta.file);
      }
    }

    for (const mod of moduleDefs) {
      sheetMap[mod.sheet].setCol(mod.enableRow, 'AA', false);
    }
    for (const moduleId of activeModuleIds) {
      const mod = moduleDefs.find((m) => m.id === moduleId);
      if (mod) {
        sheetMap[mod.sheet].setCol(mod.enableRow, 'AA', true);
      }
    }

    const runtime = WorkbookRuntime.fromSheetMap(sheetMap, {
      platformId,
      fs,
      notify: () => undefined,
      userMessage: () => undefined,
    });
    for (const [virtualPath, file] of uploadRegistry) {
      runtime.registerUploadPath(virtualPath, file);
    }
    return runtime;
  }

  /** Re-register uploads and refresh Filter/Main path cells (needed before export/re-run). */
  /**
   * True when every valid upload of the property is already registered on the runtime's file system
   * (same File instances) and the Filter/Config path cells still point at them — i.e. re-wiring would
   * only re-parse identical files. Used to skip duplicate parsing when viewing / exporting.
   */
  uploadsAlreadyWired(
    property: ValidationProperty,
    runtime: WorkbookRuntime,
    moduleIds: string[],
  ): boolean {
    const fs = runtime.fs;
    if (!(fs instanceof BrowserFileSystemBridge)) {
      return false;
    }
    const slots = getFileSlotsForModules(moduleIds, runtime.platformId);
    for (const slot of slots) {
      const upload = property.uploads[slot.slotKey];
      if (!upload) {
        continue;
      }
      const ws = runtime.tryGetSheet(slot.sheet);
      if (!ws) {
        continue;
      }
      if (slot.kind === 'folder') {
        const folderPath = `virtual/${property.id}/${slot.sheet}/${slot.col}${slot.row}/`;
        const files = (upload as UploadedFileMeta[]).filter((f) => f.valid);
        if (cleanTrim(String(ws.get(slot.row, colLetterToIndex(slot.col)) ?? '')) !== folderPath) {
          return false;
        }
        if (fs.listExcelFilesInDirectory(folderPath).length !== files.length) {
          return false;
        }
        for (const f of files) {
          if (!fs.isRegisteredFrom(`${folderPath}${f.file.name}`, f.file)) {
            return false;
          }
        }
      } else {
        const meta = upload as UploadedFileMeta;
        if (!meta.valid) {
          continue;
        }
        const virtualPath = `virtual/${property.id}/${slot.sheet}/${slot.col}${slot.row}/${meta.file.name}`;
        if (cleanTrim(String(ws.get(slot.row, colLetterToIndex(slot.col)) ?? '')) !== virtualPath) {
          return false;
        }
        if (!fs.isRegisteredFrom(virtualPath, meta.file)) {
          return false;
        }
      }
    }
    return true;
  }

  async wirePropertyUploads(
    property: ValidationProperty,
    runtime: WorkbookRuntime,
    moduleIds: string[],
    fsOverride?: BrowserFileSystemBridge,
  ): Promise<void> {
    const fs =
      fsOverride ?? (runtime.fs instanceof BrowserFileSystemBridge ? runtime.fs : undefined);
    if (!fs) {
      return;
    }
    runtime.bindFileSystem(fs);
    const platformId = runtime.platformId;
    const slots = getFileSlotsForModules(moduleIds, platformId);

    for (const slot of slots) {
      const upload = property.uploads[slot.slotKey];
      if (!upload) {
        continue;
      }
      const ws = runtime.tryGetSheet(slot.sheet);
      if (!ws) {
        continue;
      }
      if (slot.kind === 'folder') {
        const folderPath = `virtual/${property.id}/${slot.sheet}/${slot.col}${slot.row}/`;
        const files = upload as UploadedFileMeta[];
        await fs.registerFilesInFolder(
          folderPath,
          files.filter((f) => f.valid).map((f) => f.file),
        );
        ws.setCol(slot.row, slot.col, folderPath);
      } else {
        const meta = upload as UploadedFileMeta;
        if (!meta.valid) {
          continue;
        }
        const virtualPath = `virtual/${property.id}/${slot.sheet}/${slot.col}${slot.row}/${meta.file.name}`;
        await fs.registerFile(virtualPath, meta.file);
        ws.setCol(slot.row, slot.col, virtualPath);
        runtime.registerUploadPath(virtualPath, meta.file);
      }
    }
  }
}
