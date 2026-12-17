import { Injectable } from '@angular/core';

interface DirectoryPickerWindow {
  showDirectoryPicker?: (options?: { mode?: 'read' | 'readwrite'; id?: string }) => Promise<FileSystemDirectoryHandle>;
}

type IterableDirHandle = FileSystemDirectoryHandle & {
  values(): AsyncIterable<FileSystemHandle>;
};

export interface PickedFolder {
  name: string;
  files: File[];
}

/**
 * Folder access, following the Waitlist tool's File System Access pattern:
 * - input: `showDirectoryPicker({ mode: 'read' })` (direct children only, like `Dir(folder\*.xls*)`)
 * - output: `showDirectoryPicker({ mode: 'readwrite' })`, files written with `getFileHandle(name, { create: true })`
 * Browsers without the API (Firefox/Safari) fall back to `<input webkitdirectory>` for input and normal downloads for output.
 */
@Injectable({ providedIn: 'root' })
export class FolderService {
  get supported(): boolean {
    return typeof window !== 'undefined' && typeof (window as DirectoryPickerWindow).showDirectoryPicker === 'function';
  }

  /** Returns null when the user cancels. */
  async pickInputFolder(): Promise<PickedFolder | null> {
    const picker = (window as DirectoryPickerWindow).showDirectoryPicker;
    if (!picker) return null;
    try {
      const dir = (await picker.call(window, { mode: 'read', id: 'etl-input' })) as IterableDirHandle;
      const files: File[] = [];
      for await (const entry of dir.values()) {
        if (entry.kind === 'file') files.push(await (entry as FileSystemFileHandle).getFile());
      }
      return { name: dir.name, files };
    } catch (e) {
      if ((e as DOMException)?.name === 'AbortError') return null;
      throw e;
    }
  }

  /** Output folder the user selects; files are written straight into it (no sub-folders). */
  async pickOutputFolder(): Promise<FileSystemDirectoryHandle | null> {
    const picker = (window as DirectoryPickerWindow).showDirectoryPicker;
    if (!picker) return null;
    try {
      return await picker.call(window, { mode: 'readwrite', id: 'etl-output' });
    } catch (e) {
      if ((e as DOMException)?.name === 'AbortError') return null;
      throw e;
    }
  }

  async writeFile(dir: FileSystemDirectoryHandle, fileName: string, data: ArrayBuffer): Promise<void> {
    const fh = await dir.getFileHandle(fileName, { create: true });
    const w = await fh.createWritable();
    try {
      await w.write(data);
    } finally {
      await w.close();
    }
  }

  /**
   * Writes `path` ("ETL_Export/b09/file.xlsx") below `root`, creating the folders on the way, and reads the size back.
   * Returns the size on disk so the caller can check nothing was cut short.
   */
  async writeFileAt(root: FileSystemDirectoryHandle, path: string, data: ArrayBuffer, dirs?: Map<string, FileSystemDirectoryHandle>): Promise<number> {
    const parts = path.split('/').filter((p) => p !== '');
    const name = parts.pop()!;
    let dir = root;
    let acc = '';
    for (const p of parts) {
      acc += `/${p.toLowerCase()}`;
      let next = dirs?.get(acc);
      if (!next) {
        next = await dir.getDirectoryHandle(p, { create: true });
        dirs?.set(acc, next);
      }
      dir = next;
    }
    const fh = await dir.getFileHandle(name, { create: true });
    const w = await fh.createWritable();
    try {
      await w.write(data);
    } finally {
      await w.close();
    }
    return (await fh.getFile()).size;
  }

  /** Browser download (fallback when no output folder is available). */
  download(fileName: string, data: ArrayBuffer, mime = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'): void {
    const blob = new Blob([data], { type: mime });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = fileName;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 10_000);
  }
}
