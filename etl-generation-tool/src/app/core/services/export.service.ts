import { Injectable, computed, inject, signal } from '@angular/core';
import { CellValue, ModuleId, RunProgress } from '../models/etl.models';
import { MODULES, moduleById } from '../etl/module-registry';
import { BundleFileReport, PackMode } from '../export/bundle';
import { EXPORT_ROOT, ExportSource, planExport } from '../export/export-plan';
import { filterTableRows, propertyOfRow } from '../export/property-groups';
import { SheetSpec, errorSheet } from '../export/xlsx-writer';
import { EtlRunnerService } from './etl-runner.service';
import { EtlSourceService } from './etl-source.service';
import { EtlStateService } from './etl-state.service';
import { FolderService } from './folder.service';
import { ToastService } from './toast.service';

/** One ETL file of an export and what happened to it. */
export interface ExportedFile extends BundleFileReport {
  /** Handed to the user (written to the output folder, or part of the downloaded file). */
  saved: boolean;
}

export interface ExportSummary {
  at: Date;
  label: string;
  /** Output folder + parent folder, or "Browser download". */
  destination: string;
  zipName: string | null;
  files: ExportedFile[];
}

export interface PropertyExportRow {
  code: string;
  total: number;
  saved: number;
  rows: number;
  files: string[];
}

/** Per property: ETL files generated, how many were delivered, rows. */
export function summarizeExport(s: ExportSummary): PropertyExportRow[] {
  const map = new Map<string, PropertyExportRow>();
  for (const f of s.files) {
    const k = f.property.toLowerCase();
    let r = map.get(k);
    if (!r) map.set(k, (r = { code: f.property, total: 0, saved: 0, rows: 0, files: [] }));
    r.total++;
    r.rows += f.rows;
    r.files.push(f.path.split('/').pop()!);
    if (f.saved) r.saved++;
  }
  return [...map.values()].sort((a, b) => a.code.localeCompare(b.code, undefined, { numeric: true }));
}

/** Builds the .xlsx outputs (in the worker) and saves them into the folder the user selected, or downloads them. */
@Injectable({ providedIn: 'root' })
export class ExportService {
  private readonly state = inject(EtlStateService);
  private readonly runner = inject(EtlRunnerService);
  private readonly folders = inject(FolderService);
  private readonly toast = inject(ToastService);
  private readonly etlSource = inject(EtlSourceService);

  async chooseOutputFolder(): Promise<void> {
    if (!this.folders.supported) {
      this.toast.warning('This browser cannot pick an output folder. Files will be downloaded instead (use Chrome or Edge to save into a folder).');
      return;
    }
    const dir = await this.folders.pickOutputFolder();
    if (dir) {
      this.state.outputFolder.set(dir);
      this.toast.success(`Output folder set to "${dir.name}".`);
    }
  }

  private async save(fileName: string, sheets: SheetSpec[]): Promise<string> {
    const buffer = await this.runner.buildWorkbook(sheets);
    const dir = this.state.outputFolder();
    if (dir) {
      await this.folders.writeFile(dir, fileName, buffer);
      return `${dir.name}\\${fileName}`;
    }
    this.folders.download(fileName, buffer);
    return fileName;
  }

  /** What the last ETL export did (shown on the Downloads page and under the result). */
  readonly lastExport = signal<ExportSummary | null>(null);
  /** Progress of a running export ("Writing ETL_Export/b09/... (3 of 12)"). */
  readonly exportProgress = signal<RunProgress | null>(null);
  readonly exporting = computed(() => this.exportProgress() !== null);

  /**
   * ETL export. Layout: ETL_Export/<Property Code>/<ETL file>.xlsx (ExportSheetToCSV rule: title + header + data rows,
   * nothing written for an empty sheet).
   * - Output folder chosen: the folders are written straight into it.
   * - No output folder (browser download): one file is downloaded as is; several are downloaded as one ETL_Export.zip,
   *   because a browser cannot create folders.
   * - `asZip` (Download All): always ETL_Export.zip, with every property folder; with an output folder the folders are
   *   written too.
   * Every file is re-opened and checked before it is handed over, and sizes are checked after writing to disk.
   */
  private async exportSources(sources: ExportSource[], asZip: boolean, label: string): Promise<string[]> {
    if (this.exporting()) {
      this.toast.info('An export is already running.');
      return [];
    }
    const plan = planExport(sources, EXPORT_ROOT, this.etlSource.source());
    if (plan.entries.length === 0) {
      this.toast.warning(plan.empty.length ? `${label}: no data to export (${plan.empty.map((e) => e.sheet).join(', ')} have no rows).` : `${label}: nothing to export yet. Generate an ETL first.`);
      return [];
    }
    const dir = this.state.outputFolder();
    const zipName = `${EXPORT_ROOT}.zip`;
    const zip = asZip || (!dir && plan.entries.length > 1);
    const pack: PackMode = zip && dir && asZip ? 'both' : zip ? 'zip' : 'files';
    const saved: string[] = [];
    const saveIssues: string[] = [];
    this.exportProgress.set({ done: 0, total: plan.entries.length, message: 'Preparing export' });
    try {
      const bundle = await this.runner.buildBundle(plan.entries, pack, (p) => this.exportProgress.set(p));
      const files: ExportedFile[] = bundle.report.map((r) => ({ ...r, saved: false }));
      const byPath = new Map(files.map((f) => [f.path, f]));

      if (dir) {
        const dirs = new Map<string, FileSystemDirectoryHandle>();
        let n = 0;
        for (const f of bundle.files) {
          this.exportProgress.set({ done: n++, total: bundle.files.length, message: `Saving ${f.path} (${n} of ${bundle.files.length})` });
          const rec = byPath.get(f.path)!;
          try {
            const size = await this.folders.writeFileAt(dir, f.path, f.buffer, dirs);
            if (size !== f.buffer.byteLength) throw new Error(`only ${size} of ${f.buffer.byteLength} bytes were written`);
            rec.saved = true;
            saved.push(`${dir.name}\\${f.path.replace(/\//g, '\\')}`);
          } catch (e) {
            rec.problem = `could not be saved (${e instanceof Error ? e.message : e})`;
            rec.verified = false;
          }
        }
        if (bundle.zip) {
          await this.folders.writeFile(dir, zipName, bundle.zip);
          saved.push(`${dir.name}\\${zipName}`);
        }
      } else if (bundle.zip) {
        this.folders.download(zipName, bundle.zip, 'application/zip');
        for (const f of files) f.saved = f.verified;
        saved.push(zipName);
      } else {
        for (const f of bundle.files) {
          this.folders.download(f.path.split('/').pop()!, f.buffer);
          byPath.get(f.path)!.saved = true;
          saved.push(f.path.split('/').pop()!);
        }
      }
      for (const f of files) if (!f.saved && f.problem) saveIssues.push(`${f.path}: ${f.problem}`);

      const summary: ExportSummary = {
        at: new Date(),
        label,
        destination: dir ? `${dir.name}\\${EXPORT_ROOT}` : 'Browser download',
        zipName: bundle.zip ? zipName : null,
        files,
      };
      this.lastExport.set(summary);
      this.announce(summary);
    } catch (e) {
      this.toast.error(`Export failed: ${e instanceof Error ? e.message : e}`);
    } finally {
      this.exportProgress.set(null);
    }
    return saved;
  }

  /** Success / failure message: Property Code, number of ETLs, download status. */
  private announce(s: ExportSummary): void {
    const bad = s.files.filter((f) => !f.saved);
    const props = summarizeExport(s);
    const shown = props.slice(0, 4).map((p) => `${p.code}: ${p.saved}/${p.total} ETL${p.total === 1 ? '' : 's'} ${p.saved === p.total ? 'downloaded' : 'INCOMPLETE'}`);
    const more = props.length > shown.length ? ` · +${props.length - shown.length} more propert${props.length - shown.length === 1 ? 'y' : 'ies'}` : '';
    const where = s.zipName ? ` in ${s.zipName}` : '';
    if (bad.length === 0) {
      this.toast.success(`${s.label}: ${props.length} propert${props.length === 1 ? 'y' : 'ies'}, ${s.files.length} ETL file(s)${where}. ${shown.join(' · ')}${more}`);
    } else {
      this.toast.error(`${s.label}: ${bad.length} of ${s.files.length} ETL file(s) failed the check and were not downloaded. ${bad[0].path}: ${bad[0].problem}. ${shown.join(' · ')}${more}`);
    }
  }

  /** Download one module's ETL (every property in its own folder). */
  async exportModule(id: ModuleId): Promise<string[]> {
    const src = this.state.exportSource(id);
    return this.exportSources(src ? [src] : [], false, moduleById(id)?.title ?? id);
  }

  /** Download the ETL files of one property of a module (same layout: ETL_Export/<Property Code>/<ETL file>.xlsx). */
  async exportModuleProperty(id: ModuleId, code: string): Promise<string[]> {
    const src = this.state.exportSource(id);
    if (!src) return this.exportSources([], false, moduleById(id)?.title ?? id);
    const want = code.toLowerCase();
    const tables = src.tables.map((t) => {
      const pi = t.headers.findIndex((h) => h.toLowerCase() === 'property_code');
      return filterTableRows(t, (i) => propertyOfRow(t, i, pi).toLowerCase() === want);
    });
    return this.exportSources([{ ...src, tables }], false, `${moduleById(id)?.title ?? id} · ${code}`);
  }

  /** Download All: one ETL_Export.zip with a folder per property and every generated ETL of that property in it. */
  async exportAllEtls(): Promise<string[]> {
    const sources = MODULES.map((m) => this.state.exportSource(m.id)).filter((s): s is ExportSource => s !== null);
    return this.exportSources(sources, true, 'Download All');
  }

  async exportErrorReport(): Promise<void> {
    const errors = this.state.allErrors();
    if (errors.length === 0) {
      this.toast.info('There are no errors to export.');
      return;
    }
    try {
      this.toast.success(`Saved ${await this.save('ETL_Error_Report.xlsx', [errorSheet(errors)])}`);
    } catch (e) {
      this.toast.error(`Export failed: ${e instanceof Error ? e.message : e}`);
    }
  }

  /** One row per generated ETL sheet: rows, errors, status, run log. */
  async exportValidationReport(): Promise<void> {
    const rows: CellValue[][] = [['Module', 'ETL Sheet', 'Rows Generated', 'Errors', 'Status', 'Run Log']];
    for (const m of MODULES) {
      const s = this.state.state(m.id);
      if (!s.result) continue;
      for (const t of s.result.tables) {
        const errs = s.result.issues.filter((e) => e.sheet.toLowerCase() === t.sheet.toLowerCase()).length;
        rows.push([`${m.letter} ${m.title}`, t.sheet, t.rows.length, errs, errs === 0 ? 'Passed' : 'Has errors', s.result.log.join(' | ')]);
      }
    }
    if (rows.length === 1) {
      this.toast.warning('Nothing to report yet. Generate at least one ETL first.');
      return;
    }
    try {
      this.toast.success(`Saved ${await this.save('ETL_Validation_Report.xlsx', [{ name: 'Validation', aoa: rows, widths: [26, 26, 16, 10, 14, 80] }, errorSheet(this.state.allErrors())])}`);
    } catch (e) {
      this.toast.error(`Export failed: ${e instanceof Error ? e.message : e}`);
    }
  }

  async exportSheets(fileName: string, sheets: SheetSpec[]): Promise<void> {
    try {
      this.toast.success(`Saved ${await this.save(fileName, sheets)}`);
    } catch (e) {
      this.toast.error(`Export failed: ${e instanceof Error ? e.message : e}`);
    }
  }
}
