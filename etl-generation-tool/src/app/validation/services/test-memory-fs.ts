import { ExternalWorkbook, FileSystemBridge, WorkbookRuntime } from './workbook-runtime';
import { WorksheetAdapter } from '../utils/worksheet-adapter';

export type MemoryWorkbookSpec = {
  filePath: string;
  sheets: Record<string, ReturnType<WorksheetAdapter['toMatrix']>>;
};

export class MemoryFileSystemBridge implements FileSystemBridge {
  private workbooks = new Map<string, MemoryWorkbookSpec>();

  register(spec: MemoryWorkbookSpec): void {
    this.workbooks.set(spec.filePath, spec);
  }

  fileExists(filePath: string): boolean {
    return this.workbooks.has(filePath);
  }

  directoryExists(dirPath: string): boolean {
    const prefix = dirPath.endsWith('/') || dirPath.endsWith('\\') ? dirPath : `${dirPath}/`;
    for (const key of this.workbooks.keys()) {
      if (key.startsWith(prefix)) {
        return true;
      }
    }
    return this.listExcelFilesInDirectory(dirPath).length > 0;
  }

  listExcelFilesInDirectory(dirPath: string): string[] {
    const prefix = dirPath.endsWith('/') || dirPath.endsWith('\\') ? dirPath : `${dirPath}/`;
    return [...this.workbooks.keys()]
      .filter((p) => p.startsWith(prefix) && /\.xlsx?$/i.test(p))
      .sort();
  }

  openWorkbook(filePath: string): ExternalWorkbook {
    const spec = this.workbooks.get(filePath);
    if (!spec) {
      throw new Error(`Workbook not registered: ${filePath}`);
    }
    const sheetMap = new Map<string, WorksheetAdapter>();
    for (const [name, matrix] of Object.entries(spec.sheets)) {
      sheetMap.set(name, WorksheetAdapter.fromMatrix(name, matrix));
    }
    return {
      filePath,
      getSheet: (name) => sheetMap.get(name),
      worksheets: () => [...sheetMap.values()],
      close: () => undefined,
    };
  }
}

export function createTestRuntime(
  sheets: Record<string, ReturnType<WorksheetAdapter['toMatrix']>>,
  fs?: MemoryFileSystemBridge,
): WorkbookRuntime {
  const map: Record<string, WorksheetAdapter> = {};
  for (const [name, matrix] of Object.entries(sheets)) {
    map[name] = WorksheetAdapter.fromMatrix(name, matrix);
  }
  return WorkbookRuntime.fromSheetMap(map, { fs });
}
