const ALLOWED_EXT = /\.(xlsx|xls|xlsm|csv)$/i;
const ALLOWED_EXT_WITH_PDF = /\.(xlsx|xls|xlsm|csv|pdf)$/i;

export function isAllowedUploadFile(name: string, allowPdf = false): boolean {
  return (allowPdf ? ALLOWED_EXT_WITH_PDF : ALLOWED_EXT).test(name);
}

export function filterUploadFiles(
  files: File[],
  folderMode: boolean,
  allowPdf = false,
): { accepted: File[]; rejected: boolean } {
  if (folderMode) {
    const accepted = files.filter((f) => isAllowedUploadFile(f.name, allowPdf));
    return { accepted, rejected: accepted.length < files.length };
  }
  const first = files[0];
  if (!first) {
    return { accepted: [], rejected: false };
  }
  if (!isAllowedUploadFile(first.name, allowPdf)) {
    return { accepted: [], rejected: true };
  }
  return { accepted: [first], rejected: false };
}

export const UPLOAD_FORMAT_HINT = '.xlsx, .xls, .xlsm, .csv';

/** Report files out of a picked or dropped folder: Excel/CSV only, without Excel's "~$name.xlsx" lock files. */
export function reportFilesFromFolder(files: File[]): File[] {
  return files.filter((f) => !f.name.startsWith('~$') && isAllowedUploadFile(f.name));
}

/**
 * The file-system entries of a drop. Must be called inside the drop handler (the browser clears the drag data afterwards).
 * Used to tell a dropped folder from dropped files.
 */
export function droppedEntries(dt: DataTransfer | null): FileSystemEntry[] {
  return [...(dt?.items ?? [])]
    .map((item) => (item.kind === 'file' ? item.webkitGetAsEntry?.() ?? null : null))
    .filter((entry): entry is FileSystemEntry => !!entry);
}

/** All files inside the given entries (folders are read recursively). */
export async function readEntryFiles(entries: FileSystemEntry[]): Promise<File[]> {
  const out: File[] = [];
  const walk = async (entry: FileSystemEntry): Promise<void> => {
    if (entry.isFile) {
      out.push(await new Promise<File>((resolve, reject) => (entry as FileSystemFileEntry).file(resolve, reject)));
      return;
    }
    const reader = (entry as FileSystemDirectoryEntry).createReader();
    // readEntries returns the children in batches; keep reading until an empty batch comes back
    for (;;) {
      const batch = await new Promise<FileSystemEntry[]>((resolve, reject) => reader.readEntries(resolve, reject));
      if (batch.length === 0) {
        return;
      }
      for (const child of batch) {
        await walk(child);
      }
    }
  };
  for (const entry of entries) {
    await walk(entry);
  }
  return out;
}
