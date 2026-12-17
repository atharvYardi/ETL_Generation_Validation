import { ChangeDetectionStrategy, Component, computed, effect, inject, input, signal, untracked } from '@angular/core';
import { CommonModule } from '@angular/common';
import { PropertyBatchService } from '../../services/property-batch.service';
import { buildingComplianceSlotKey, propertyMatrixSlotKey } from '../../services/module-slot.registry';
import { DocumentUploadPanelComponent } from '../../shared/document-upload-panel.component';
import { AppIconComponent } from '../../shared/icon.component';
import { filterUploadFiles } from '../../shared/upload-file.utils';
import { propertyDisplayLabel } from '../../utils/folder-export';
import { SHARED_SOURCES } from '../../../core/etl/module-registry';
import { PickedInput, UploadCardComponent } from '../../../shared/upload-card.component';

@Component({
  selector: 'app-batch-bulk-matrix-upload',
  standalone: true,
  imports: [CommonModule, DocumentUploadPanelComponent, AppIconComponent, UploadCardComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  templateUrl: './batch-bulk-matrix-upload.component.html',
  styleUrl: './batch-bulk-matrix-upload.component.scss',
})
export class BatchBulkMatrixUploadComponent {
  readonly batch = inject(PropertyBatchService);

  // The picks live in PropertyBatchService (session state), so coming back to Data Setup shows them again.
  readonly matrixFiles = signal<File[]>(this.batch.stage1MatrixFiles());
  readonly complianceFiles = signal<File[]>(this.batch.stage1ComplianceFiles());
  readonly optionalFile = signal<File | null>(this.batch.stage1OptionalFile());
  /** Slim layout used on the Data Setup dashboard (other hosts keep the original look). */
  readonly compact = input(false);
  /** Same two large upload cards as the ETL Generation Dashboard (Browse Folder / Browse Files). */
  readonly dashboard = input(false);
  protected readonly matrixDef = { ...SHARED_SOURCES.matrix, label: 'Property Matrix', hint: '', required: false };
  protected readonly complianceDef = { ...SHARED_SOURCES.compliance, label: 'Compliance Workbook', hint: '' };
  /** Name of the folder the files were picked from ("Folder: b09"), shown by the upload card. */
  protected readonly matrixPickName = signal('');
  protected readonly compliancePickName = signal('');
  /** The optional supporting document is collapsed until the user asks for it (or one is already loaded). */
  readonly optionalExpanded = signal(false);
  readonly showOptional = computed(() => this.optionalExpanded() || !!this.optionalFile());
  readonly busy = signal(false);
  readonly importSummary = signal<string | null>(null);
  readonly importError = signal<string | null>(null);

  private importTimer: ReturnType<typeof setTimeout> | null = null;

  constructor() {
    // Keep the local file lists in step with the stored Data Setup picks, so that clearing the stored data
    // (e.g. switching platform while this page is open) also empties what this page shows.
    effect(() => {
      const matrix = this.batch.stage1MatrixFiles();
      const compliance = this.batch.stage1ComplianceFiles();
      const optional = this.batch.stage1OptionalFile();
      untracked(() => {
        this.matrixFiles.set(matrix);
        this.complianceFiles.set(compliance);
        this.optionalFile.set(optional);
        if (!matrix.length && !compliance.length) {
          if (this.importTimer) {
            clearTimeout(this.importTimer);
            this.importTimer = null;
          }
          this.importSummary.set(null);
          this.importError.set(null);
          this.matrixPickName.set('');
          this.compliancePickName.set('');
        }
      });
    });
  }

  readonly propertyCards = computed(() => {
    const matrixKey = propertyMatrixSlotKey();
    const complianceKey = buildingComplianceSlotKey();
    return this.batch.properties().map((p) => ({
      id: p.id,
      label: propertyDisplayLabel(p),
      hasMatrix: !!p.uploads[matrixKey],
      hasCompliance: !!p.uploads[complianceKey],
    }));
  });

  readonly readyForNext = computed(() => {
    const cards = this.propertyCards();
    if (!cards.length) {
      return false;
    }
    return cards.every((c) => c.hasMatrix && c.hasCompliance);
  });

  matrixSummary(): string | null {
    const files = this.matrixFiles();
    if (!files.length) {
      return null;
    }
    if (files.length === 1) {
      return files[0]!.name;
    }
    return `${files.length} files selected`;
  }

  complianceSummary(): string | null {
    const files = this.complianceFiles();
    if (!files.length) {
      return null;
    }
    if (files.length === 1) {
      return files[0]!.name;
    }
    return `${files.length} files selected`;
  }

  onMatrixFiles(files: File[]): void {
    this.matrixFiles.set(this.mergeExcelFiles([...this.matrixFiles(), ...files]));
    this.batch.updateStage1PendingFiles(this.matrixFiles(), this.complianceFiles());
    this.scheduleAutoImport();
  }

  onComplianceFiles(files: File[]): void {
    this.complianceFiles.set(this.mergeExcelFiles([...this.complianceFiles(), ...files]));
    this.batch.updateStage1PendingFiles(this.matrixFiles(), this.complianceFiles());
    this.scheduleAutoImport();
  }

  /** Dashboard cards hand over the complete list (new files already merged with the earlier ones, or a folder). */
  onMatrixPicked(p: PickedInput): void {
    this.matrixPickName.set(p.name);
    this.matrixFiles.set(this.mergeExcelFiles(p.files));
    this.batch.updateStage1PendingFiles(this.matrixFiles(), this.complianceFiles());
    this.scheduleAutoImport();
  }

  onCompliancePicked(p: PickedInput): void {
    this.compliancePickName.set(p.name);
    this.complianceFiles.set(this.mergeExcelFiles(p.files));
    this.batch.updateStage1PendingFiles(this.matrixFiles(), this.complianceFiles());
    this.scheduleAutoImport();
  }

  clearMatrix(): void {
    this.matrixPickName.set('');
    this.matrixFiles.set([]);
    this.batch.updateStage1PendingFiles(this.matrixFiles(), this.complianceFiles());
    this.scheduleAutoImport();
  }

  clearCompliance(): void {
    this.compliancePickName.set('');
    this.complianceFiles.set([]);
    this.batch.updateStage1PendingFiles(this.matrixFiles(), this.complianceFiles());
    this.scheduleAutoImport();
  }

  matrixFileMeta(): string | null {
    return this.formatFileMeta(this.matrixFiles()[0]);
  }

  complianceFileMeta(): string | null {
    return this.formatFileMeta(this.complianceFiles()[0]);
  }

  optionalSummary(): string | null {
    return this.optionalFile()?.name ?? null;
  }

  optionalFileMeta(): string | null {
    return this.formatFileMeta(this.optionalFile() ?? undefined);
  }

  onOptionalFiles(files: File[]): void {
    this.optionalFile.set(files[0] ?? null);
    this.batch.updateStage1OptionalFile(this.optionalFile());
  }

  clearOptional(): void {
    this.optionalFile.set(null);
    this.batch.updateStage1OptionalFile(null);
  }

  private formatFileMeta(file: File | undefined): string | null {
    if (!file) {
      return null;
    }
    const mb = file.size / (1024 * 1024);
    const size = mb >= 0.1 ? `${mb.toFixed(1)} MB` : `${(file.size / 1024).toFixed(1)} KB`;
    const uploaded = new Date(file.lastModified);
    const date = uploaded.toLocaleDateString('en-US', {
      month: 'numeric',
      day: 'numeric',
      year: 'numeric',
    });
    const time = uploaded.toLocaleTimeString(undefined, {
      hour: 'numeric',
      minute: '2-digit',
      hour12: true,
    });
    return `${size} • Uploaded on ${date} ${time}`;
  }

  private scheduleAutoImport(): void {
    if (this.importTimer) {
      clearTimeout(this.importTimer);
    }
    this.importTimer = setTimeout(() => void this.runAutoImport(), 400);
  }

  private mergeExcelFiles(files: File[]): File[] {
    const { accepted } = filterUploadFiles(files, true);
    const seen = new Set<string>();
    return accepted.filter((f) => {
      if (seen.has(f.name)) {
        return false;
      }
      seen.add(f.name);
      return true;
    });
  }

  private async runAutoImport(): Promise<void> {
    const matrix = this.matrixFiles();
    const compliance = this.complianceFiles();
    if (!matrix.length && !compliance.length) {
      this.importSummary.set(null);
      this.importError.set(null);
      return;
    }
    if (this.busy()) {
      return;
    }
    this.busy.set(true);
    this.importError.set(null);
    try {
      const result = await this.batch.importFromMatrixAndComplianceFolders(matrix, compliance);
      const count = this.batch.properties().length;
      if (count === 0) {
        this.importSummary.set(null);
        this.importError.set('No properties could be created from the selected files.');
        return;
      }
      const parts = [`${count} propert${count === 1 ? 'y' : 'ies'} loaded`];
      if (result.created) {
        parts.push(`${result.created} new`);
      }
      if (result.updated) {
        parts.push(`${result.updated} updated`);
      }
      this.importSummary.set(parts.join(' · '));
    } catch {
      this.importError.set('Import failed. Check that files are valid Excel workbooks.');
    } finally {
      this.busy.set(false);
    }
  }
}
