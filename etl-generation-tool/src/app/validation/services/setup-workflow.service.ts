import { Injectable, computed, inject, signal } from '@angular/core';
import { PropertyBatchService } from './property-batch.service';
import { WorkbookSessionService } from './workbook-session.service';
import { ValidationPlatformService } from './validation-platform.service';
import {
  PropertyCodeExtractionRow,
  PropertyCodeExtractionService,
} from './property-code-extraction.service';
import {
  buildingComplianceSlotKey,
  getFileSlotsForModules,
} from './module-slot.registry';

export type SetupWorkflowStage = 1 | 2 | 3 | 4;

const STAGE_LABELS: Record<SetupWorkflowStage, string> = {
  1: 'Load Files',
  2: 'Validate Data',
  3: 'Extract Property Codes',
  4: 'Review & Complete',
};

@Injectable({ providedIn: 'root' })
export class SetupWorkflowService {
  private readonly batch = inject(PropertyBatchService);
  private readonly session = inject(WorkbookSessionService);
  private readonly platform = inject(ValidationPlatformService);
  private readonly extraction = inject(PropertyCodeExtractionService);

  readonly stage = signal<SetupWorkflowStage>(1);
  readonly extractionRows = signal<PropertyCodeExtractionRow[]>([]);
  readonly extractionBusy = signal(false);
  readonly stageBlockReason = signal<string | null>(null);

  readonly stageLabels = STAGE_LABELS;

  readonly useMultiProperty = computed(() => this.batch.properties().length > 0);

  readonly stage1Complete = computed(() => {
    const props = this.batch.properties();
    if (props.length === 0) {
      return this.singlePropertyFilesReady();
    }
    // The Property Matrix is optional; the Compliance Workbook is required for every property.
    const complianceKey = buildingComplianceSlotKey();
    return props.every((p) => !!p.uploads[complianceKey]);
  });

  readonly stage2Complete = computed(() => {
    if (this.batch.properties().length === 0) {
      return this.session.lastRunModules().length > 0;
    }
    return Object.keys(this.batch.jobResults()).length > 0;
  });

  readonly stage3Complete = computed(() => {
    if (this.batch.properties().length === 0) {
      return true;
    }
    const rows = this.extractionRows();
    if (rows.length === 0) {
      return false;
    }
    return rows.every((r) => r.mappingStatus === 'matched');
  });

  private singlePropertyFilesReady(): boolean {
    const mod = this.session.moduleDefinition('property');
    if (!mod) {
      return false;
    }
    const slots = getFileSlotsForModules(['property'], this.platform.platformId()).filter(
      (s) => s.required,
    );
    return slots.every((s) => !!this.session.slotLabel(s.sheet, s.row, s.col));
  }

  stageState(n: SetupWorkflowStage): 'active' | 'complete' | 'upcoming' {
    const current = this.stage();
    if (n === current) {
      return 'active';
    }
    if (n < current) {
      return 'complete';
    }
    return 'upcoming';
  }

  goToStage(target: SetupWorkflowStage): void {
    if (target <= this.stage()) {
      this.stage.set(target);
      this.stageBlockReason.set(null);
    }
  }

  async next(): Promise<boolean> {
    const current = this.stage();
    this.stageBlockReason.set(null);

    if (current === 1) {
      if (!this.stage1Complete()) {
        const props = this.batch.properties();
        if (props.length > 0) {
          this.stageBlockReason.set(
            'Each property needs a compliance workbook. A single shared Property Matrix file (e.g. CONAM Property Matrix) is applied to all properties automatically.',
          );
        } else {
          this.stageBlockReason.set(
            'Upload a shared Property Matrix and one compliance workbook per property, or complete required Property module files for a single-property run.',
          );
        }
        return false;
      }
      this.batch.syncSharedUploadsForAllProperties();
      this.stage.set(2);
      return true;
    }

    if (current === 2) {
      if (!this.stage2Complete()) {
        this.stageBlockReason.set(
          'Run validation for the required modules before continuing. Use Validate on each module or Run validation for all properties.',
        );
        return false;
      }
      if (this.batch.properties().length === 0) {
        this.stage.set(4);
        return true;
      }
      await this.runExtraction();
      this.stage.set(3);
      return true;
    }

    if (current === 3) {
      if (!this.stage3Complete()) {
        this.stageBlockReason.set(
          'Resolve unmatched or duplicate property codes in the extraction table before continuing.',
        );
        return false;
      }
      for (const row of this.extractionRows()) {
        this.batch.updatePropertyCode(row.propertyId, row.resolvedCode);
      }
      this.stage.set(4);
      return true;
    }

    return false;
  }

  back(): void {
    const current = this.stage();
    if (current > 1) {
      this.stage.set((current - 1) as SetupWorkflowStage);
      this.stageBlockReason.set(null);
    }
  }

  async runExtraction(): Promise<void> {
    const props = this.batch.properties();
    if (props.length === 0) {
      this.extractionRows.set([]);
      return;
    }
    this.extractionBusy.set(true);
    try {
      const rows = await this.extraction.extractForProperties(props);
      this.extractionRows.set(rows);
    } finally {
      this.extractionBusy.set(false);
    }
  }

  updateExtractionCode(propertyId: string, code: string): void {
    const rows = this.extractionRows().map((r) =>
      r.propertyId === propertyId ? { ...r, resolvedCode: code.trim() } : r,
    );
    this.extraction.refreshMappingStatuses(rows, this.batch.properties());
    this.extractionRows.set([...rows]);
  }

  reset(): void {
    this.stage.set(1);
    this.extractionRows.set([]);
    this.stageBlockReason.set(null);
  }
}
