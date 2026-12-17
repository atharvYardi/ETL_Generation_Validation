import { cleanTrim } from './excel-common';
import { WorksheetAdapter } from './worksheet-adapter';
import { WorkbookRuntime } from '../services/workbook-runtime';

export function readFilterPath(
  runtime: WorkbookRuntime,
  filterSheet: WorksheetAdapter,
  row: number,
  colLetter: string,
): string {
  let p = cleanTrim(filterSheet.getCol(row, colLetter) ?? '');
  if (p !== '') {
    return p;
  }
  const main = runtime.tryGetSheet('Main_Filter');
  if (main) {
    p = cleanTrim(main.getCol(row, colLetter) ?? '');
  }
  return p;
}

export function readFilterMergedPath(
  runtime: WorkbookRuntime,
  filterSheet: WorksheetAdapter,
  row: number,
  colStart: string,
): string {
  let p = cleanTrim(filterSheet.getCol(row, colStart) ?? '');
  if (p !== '') {
    return p;
  }
  const main = runtime.tryGetSheet('Main_Filter');
  if (main) {
    p = cleanTrim(main.getCol(row, colStart) ?? '');
  }
  return p;
}

export function pathExists(runtime: WorkbookRuntime, path: string): boolean {
  const p = cleanTrim(path);
  if (p === '') {
    return false;
  }
  if (runtime.fs?.fileExists(p)) {
    return true;
  }
  return runtime.resolveUpload(p) !== undefined;
}
