import { Injectable, OnDestroy } from '@angular/core';
import { EtlModuleResult, InputFile, ModuleId, RunOptions, RunProgress, ScanEntry } from '../models/etl.models';
import { BundleEntry, BundleResult, PackMode } from '../export/bundle';
import { SheetSpec } from '../export/xlsx-writer';
import { LayoutMapping } from '../etl/layout-mapping';
import type { WorkerRequest, WorkerResponse } from '../etl/etl.worker';

interface Pending {
  resolve: (v: WorkerResponse) => void;
  reject: (e: Error) => void;
  onProgress?: (p: RunProgress) => void;
}

/**
 * Owns the ETL Web Worker. ETL generation and xlsx writing run off the UI thread; file buffers are transferred
 * (not copied) so large workbooks do not double memory. Requests are processed one at a time inside the worker.
 */
@Injectable({ providedIn: 'root' })
export class EtlRunnerService implements OnDestroy {
  private worker: Worker | null = null;
  private nextId = 1;
  private readonly pending = new Map<number, Pending>();

  private ensureWorker(): Worker {
    if (!this.worker) {
      this.worker = new Worker(new URL('../etl/etl.worker', import.meta.url), { type: 'module' });
      this.worker.onmessage = ({ data }: MessageEvent<WorkerResponse>) => {
        const p = this.pending.get(data.jobId);
        if (!p) return;
        if (data.type === 'progress') {
          p.onProgress?.(data.progress);
          return;
        }
        this.pending.delete(data.jobId);
        if (data.type === 'error') p.reject(new Error(data.message));
        else p.resolve(data);
      };
      this.worker.onerror = (ev) => {
        for (const [id, p] of this.pending) {
          p.reject(new Error(ev.message || 'ETL worker failed'));
          this.pending.delete(id);
        }
      };
    }
    return this.worker;
  }

  private post(req: WorkerRequest, transfer: Transferable[], onProgress?: (p: RunProgress) => void): Promise<WorkerResponse> {
    return new Promise<WorkerResponse>((resolve, reject) => {
      this.pending.set(req.jobId, { resolve, reject, onProgress });
      this.ensureWorker().postMessage(req, transfer);
    });
  }

  /** Generate a module's ETL output. Input buffers are transferred to the worker (the caller's copies become detached). */
  async run(moduleId: ModuleId, files: InputFile[], onProgress?: (p: RunProgress) => void, options?: RunOptions): Promise<EtlModuleResult> {
    const jobId = this.nextId++;
    const res = await this.post({ jobId, kind: 'run', moduleId, files, options }, files.map((f) => f.buffer), onProgress);
    if (res.type !== 'result') throw new Error('Unexpected worker response');
    return res.result;
  }

  /** Build an .xlsx in the worker. */
  async buildWorkbook(sheets: SheetSpec[]): Promise<ArrayBuffer> {
    const jobId = this.nextId++;
    const res = await this.post({ jobId, kind: 'export', sheets }, []);
    if (res.type !== 'file') throw new Error('Unexpected worker response');
    return res.buffer;
  }

  /** Writes and verifies every ETL file (and optionally packs them into a ZIP) in the worker. */
  async buildBundle(entries: BundleEntry[], pack: PackMode, onProgress?: (p: RunProgress) => void): Promise<BundleResult> {
    const jobId = this.nextId++;
    const res = await this.post({ jobId, kind: 'bundle', entries, pack }, [], onProgress);
    if (res.type !== 'bundle') throw new Error('Unexpected worker response');
    return res.bundle;
  }

  /** Which property each uploaded file belongs to. Buffers are transferred, so pass freshly read ones. */
  async scan(files: InputFile[], layout?: LayoutMapping | null): Promise<ScanEntry[]> {
    const jobId = this.nextId++;
    const res = await this.post({ jobId, kind: 'scan', files, layout }, files.map((f) => f.buffer));
    if (res.type !== 'scan') throw new Error('Unexpected worker response');
    return res.entries;
  }

  /** A layout suggested from the uploaded Property Matrix / Compliance Workbooks. Buffers are transferred. */
  async suggestLayout(files: InputFile[]): Promise<LayoutMapping> {
    const jobId = this.nextId++;
    const res = await this.post({ jobId, kind: 'layout-suggest', files }, files.map((f) => f.buffer));
    if (res.type !== 'layout') throw new Error('Unexpected worker response');
    return res.layout;
  }

  ngOnDestroy(): void {
    this.worker?.terminate();
  }
}
