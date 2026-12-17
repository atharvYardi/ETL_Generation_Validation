import { ExternalWorkbook, FileSystemBridge, WorkbookRuntime } from './workbook-runtime';

/** In-browser virtual paths for uploaded Excel files (replaces local disk in VBA). */
export class BrowserFileSystemBridge implements FileSystemBridge {
  private readonly workbooks = new Map<string, ExternalWorkbook>();
  /** The uploaded File each virtual path was parsed from (lets callers skip re-parsing unchanged uploads). */
  private readonly sourceFiles = new Map<string, File>();

  registerWorkbook(virtualPath: string, workbook: ExternalWorkbook): void {
    const key = this.normalizePath(virtualPath);
    this.workbooks.set(key, workbook);
    this.sourceFiles.delete(key);
  }

  async registerFile(virtualPath: string, file: File): Promise<void> {
    const key = this.normalizePath(virtualPath);
    const buf = await file.arrayBuffer();
    const wb = WorkbookRuntime.loadExternalFromXlsxBuffer(key, buf);
    this.workbooks.set(key, wb);
    this.sourceFiles.set(key, file);
  }

  /** True when this exact File instance is what is currently registered at the path. */
  isRegisteredFrom(virtualPath: string, file: File): boolean {
    const key = this.normalizePath(virtualPath);
    return this.workbooks.has(key) && this.sourceFiles.get(key) === file;
  }

  async registerFilesInFolder(virtualFolderPath: string, files: File[]): Promise<void> {
    const prefix = this.ensureTrailingSlash(virtualFolderPath);
    for (const file of files) {
      await this.registerFile(`${prefix}${file.name}`, file);
    }
  }

  fileExists(filePath: string): boolean {
    return this.workbooks.has(this.normalizePath(filePath));
  }

  directoryExists(dirPath: string): boolean {
    return this.listExcelFilesInDirectory(dirPath).length > 0;
  }

  listExcelFilesInDirectory(dirPath: string): string[] {
    const prefix = this.ensureTrailingSlash(dirPath);
    return [...this.workbooks.keys()]
      .filter((p) => p.startsWith(prefix) && /\.(xlsx|xls|xlsm)$/i.test(p))
      .sort();
  }

  openWorkbook(filePath: string): ExternalWorkbook {
    const key = this.normalizePath(filePath);
    const wb = this.workbooks.get(key);
    if (!wb) {
      throw new Error(`Uploaded file not found: ${filePath}`);
    }
    return wb;
  }

  clear(): void {
    this.workbooks.clear();
    this.sourceFiles.clear();
  }

  /** Drop every registered workbook whose virtual path starts with the prefix. */
  removeByPrefix(prefix: string): void {
    const p = this.normalizePath(prefix);
    for (const key of [...this.workbooks.keys()]) {
      if (key.startsWith(p)) {
        this.workbooks.delete(key);
        this.sourceFiles.delete(key);
      }
    }
  }

  private normalizePath(path: string): string {
    return path.replace(/\\/g, '/');
  }

  private ensureTrailingSlash(path: string): string {
    const p = this.normalizePath(path.trim());
    return p.endsWith('/') ? p : `${p}/`;
  }
}
