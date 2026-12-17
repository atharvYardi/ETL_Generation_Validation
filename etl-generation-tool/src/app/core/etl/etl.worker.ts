/// <reference lib="webworker" />
import { EtlModuleResult, InputFile, ModuleId, RunOptions, RunProgress, ScanEntry } from '../models/etl.models';
import { SheetSpec, writeWorkbook } from '../export/xlsx-writer';
import { BundleEntry, BundleResult, PackMode, buildBundle } from '../export/bundle';
import { runModule, scanFiles } from './etl-engine';
import { LayoutMapping } from './layout-mapping';
import { suggestLayoutFromFiles } from './layout-template';

export type WorkerRequest =
  | { jobId: number; kind: 'run'; moduleId: ModuleId; files: InputFile[]; options?: RunOptions }
  | { jobId: number; kind: 'export'; sheets: SheetSpec[] }
  | { jobId: number; kind: 'bundle'; entries: BundleEntry[]; pack: PackMode }
  | { jobId: number; kind: 'scan'; files: InputFile[]; layout?: LayoutMapping | null }
  | { jobId: number; kind: 'layout-suggest'; files: InputFile[] };

export type WorkerResponse =
  | { jobId: number; type: 'progress'; progress: RunProgress }
  | { jobId: number; type: 'result'; result: EtlModuleResult }
  | { jobId: number; type: 'file'; buffer: ArrayBuffer }
  | { jobId: number; type: 'bundle'; bundle: BundleResult }
  | { jobId: number; type: 'scan'; entries: ScanEntry[] }
  | { jobId: number; type: 'layout'; layout: LayoutMapping }
  | { jobId: number; type: 'error'; message: string };

addEventListener('message', ({ data }: MessageEvent<WorkerRequest>) => {
  const post = (r: WorkerResponse, transfer: Transferable[] = []) => postMessage(r, transfer);
  try {
    switch (data.kind) {
      case 'run': {
        const result = runModule(data.moduleId, data.files, (progress) => post({ jobId: data.jobId, type: 'progress', progress }), data.options);
        post({ jobId: data.jobId, type: 'result', result });
        break;
      }
      case 'export': {
        const buffer = writeWorkbook(data.sheets);
        post({ jobId: data.jobId, type: 'file', buffer }, [buffer]);
        break;
      }
      case 'bundle': {
        const bundle = buildBundle(data.entries, data.pack, (progress) => post({ jobId: data.jobId, type: 'progress', progress }));
        const transfer = bundle.files.map((f) => f.buffer);
        if (bundle.zip) transfer.push(bundle.zip);
        post({ jobId: data.jobId, type: 'bundle', bundle }, transfer);
        break;
      }
      case 'scan': {
        post({ jobId: data.jobId, type: 'scan', entries: scanFiles(data.files, data.layout) });
        break;
      }
      case 'layout-suggest': {
        post({ jobId: data.jobId, type: 'layout', layout: suggestLayoutFromFiles(data.files) });
        break;
      }
    }
  } catch (e) {
    post({ jobId: data.jobId, type: 'error', message: e instanceof Error ? e.message : String(e) });
  }
});
