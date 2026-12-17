import type { ValidationProperty } from '../models/property-batch.models';

/** Sanitize a segment for use as a folder name on Windows/macOS. */
export function sanitizeFolderName(name: string): string {
  const trimmed = name.trim().replace(/[\s.]+$/g, '');
  const safe = trimmed.replace(/[<>:"/\\|?*\x00-\x1f]/g, '_').replace(/\s+/g, '_');
  return safe.slice(0, 80) || 'Property';
}

/** Prefer property code (Voyager / matrix id), then display name. */
export function propertyExportFolderName(property: ValidationProperty): string {
  const code = property.code?.trim();
  if (code) {
    return sanitizeFolderName(code);
  }
  return sanitizeFolderName(property.name);
}

export function propertyDisplayLabel(property: ValidationProperty): string {
  const code = property.code?.trim();
  if (code) {
    const name = property.name?.trim();
    // when the name is only the code again (b09 / b09) show it once
    return !name || name.toLowerCase() === code.toLowerCase() ? code : `${code} — ${name}`;
  }
  return property.name;
}

type DirectoryHandle = FileSystemDirectoryHandle & {
  queryPermission?: (descriptor: { mode: 'readwrite' | 'read' }) => Promise<PermissionState>;
  requestPermission?: (descriptor: { mode: 'readwrite' | 'read' }) => Promise<PermissionState>;
};

declare global {
  interface Window {
    showDirectoryPicker?: (options?: { mode?: 'read' | 'readwrite' }) => Promise<DirectoryHandle>;
  }
}

/** Ask the user where to save exports (Chrome/Edge; requires secure context). */
export async function pickExportDirectory(): Promise<DirectoryHandle | null> {
  if (typeof window === 'undefined' || !window.showDirectoryPicker) {
    return null;
  }
  try {
    return await window.showDirectoryPicker({ mode: 'readwrite' });
  } catch (err) {
    if (err instanceof DOMException && err.name === 'AbortError') {
      return null;
    }
    throw err;
  }
}

export async function ensureDirectoryWriteAccess(root: DirectoryHandle): Promise<boolean> {
  if (typeof root.queryPermission !== 'function') {
    return true;
  }
  let permission = await root.queryPermission({ mode: 'readwrite' });
  if (permission === 'granted') {
    return true;
  }
  if (typeof root.requestPermission === 'function') {
    permission = await root.requestPermission({ mode: 'readwrite' });
  }
  return permission === 'granted';
}

export async function writeBlobToPropertyFolder(
  root: DirectoryHandle,
  folderName: string,
  fileName: string,
  blob: Blob,
): Promise<void> {
  const dir = await root.getDirectoryHandle(folderName, { create: true });
  const fileHandle = await dir.getFileHandle(fileName, { create: true });
  const writable = await fileHandle.createWritable();
  try {
    await writable.write(blob);
  } finally {
    await writable.close();
  }
}

/** Fallback when folder picker is unavailable — avoids blocked multi-download bursts. */
export async function downloadBlobsSequential(
  files: { blob: Blob; fileName: string }[],
  gapMs = 350,
): Promise<void> {
  for (let i = 0; i < files.length; i++) {
    downloadBlob(files[i]!.blob, files[i]!.fileName);
    if (i < files.length - 1 && gapMs > 0) {
      await new Promise((r) => setTimeout(r, gapMs));
    }
  }
}

/** Fallback when showDirectoryPicker is unavailable. */
export function downloadBlob(blob: Blob, fileName: string): boolean {
  if (!blob || blob.size === 0) {
    console.error(`[Download] "${fileName}" was not saved: the generated file is empty.`);
    return false;
  }
  let url = '';
  try {
    url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = fileName;
    a.rel = 'noopener';
    a.style.display = 'none';
    document.body.appendChild(a);
    a.click();
    document.body.removeChild(a);
  } catch (err) {
    console.error(`[Download] "${fileName}" could not be started (${blob.size} bytes).`, err);
    if (url) {
      URL.revokeObjectURL(url);
    }
    return false;
  }
  console.info(`[Download] "${fileName}" started (${blob.size} bytes).`);
  // Revoking right after click() can cancel the download in some browsers; wait until it has started.
  // Large exports need more time before the browser has read the blob.
  window.setTimeout(() => URL.revokeObjectURL(url), blob.size > 20_000_000 ? 300_000 : 60_000);
  return true;
}

/** Excel client report download helper (ArrayBuffer from ExcelJS). */
export function downloadExcelBuffer(buffer: ArrayBuffer, fileName: string): boolean {
  const blob = new Blob([buffer], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  });
  return downloadBlob(blob, fileName.endsWith('.xlsx') ? fileName : `${fileName}.xlsx`);
}
