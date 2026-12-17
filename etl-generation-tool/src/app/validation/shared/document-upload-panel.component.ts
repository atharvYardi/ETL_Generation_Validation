import { ChangeDetectionStrategy, Component, HostBinding, input, output, signal } from '@angular/core';
import { CommonModule } from '@angular/common';
import { filterUploadFiles, UPLOAD_FORMAT_HINT } from './upload-file.utils';
import { AppIconComponent, type IconName } from './icon.component';

@Component({
  selector: 'app-document-upload-panel',
  standalone: true,
  imports: [CommonModule, AppIconComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  templateUrl: './document-upload-panel.component.html',
  styleUrl: './document-upload-panel.component.scss',
})
export class DocumentUploadPanelComponent {
  label = input.required<string>();
  description = input<string | null>(null);
  required = input(true);
  multiple = input(false);
  folderMode = input(false);
  fileName = input<string | null>(null);
  fileSizeLabel = input<string | null>(null);
  invalid = input(false);
  hint = input<string | null>(null);
  appearance = input<'default' | 'yardi' | 'dashboard'>('default');
  fileDetailMeta = input<string | null>(null);
  /** Colored file-type icon on Yardi rows (matches Compliance Manager mock). */
  iconVariant = input<'blue' | 'green' | 'purple'>('blue');
  /** Icon shown in the panel header tile (display only). */
  iconName = input<IconName>('file-spreadsheet');
  accept = input<string>('.xlsx,.xls,.xlsm,.csv');
  formatHintOverride = input<string | null>(null);
  allowPdf = input(false);
  /** Slim layout: one-line file row and a single-row drop zone. */
  compact = input(false);
  /**
   * Also offers "Browse Folder" and accepts a dropped folder (all the Excel/CSV files inside it are added).
   * Only used together with multiple = true; the files then go through the same filesSelected output as single files.
   */
  allowFolder = input(false);

  @HostBinding('class.upload-host--yardi')
  get yardiHost(): boolean {
    return this.appearance() === 'yardi';
  }

  filesSelected = output<File[]>();
  clear = output<void>();

  readonly dragOver = signal(false);
  readonly rejectMessage = signal<string | null>(null);
  readonly defaultFormatHint = UPLOAD_FORMAT_HINT;

  formatHint(): string {
    return this.formatHintOverride() ?? this.defaultFormatHint;
  }

  hasFile(): boolean {
    return !!this.fileName();
  }

  onDragOver(event: DragEvent): void {
    event.preventDefault();
    event.stopPropagation();
    this.dragOver.set(true);
    this.rejectMessage.set(null);
  }

  onDragLeave(event: DragEvent): void {
    event.preventDefault();
    event.stopPropagation();
    // moving between child elements fires dragleave too; only clear the highlight when the pointer really leaves
    const host = event.currentTarget as HTMLElement | null;
    const next = event.relatedTarget as Node | null;
    if (host && next && host.contains(next)) {
      return;
    }
    this.dragOver.set(false);
  }

  onDrop(event: DragEvent): void {
    event.preventDefault();
    event.stopPropagation();
    this.dragOver.set(false);
    if (this.allowFolder()) {
      // the entries must be read now: the browser clears the drag data after this handler returns
      const entries = [...(event.dataTransfer?.items ?? [])]
        .map((item) => (item.kind === 'file' ? item.webkitGetAsEntry?.() ?? null : null))
        .filter((entry): entry is FileSystemEntry => !!entry);
      if (entries.some((entry) => entry.isDirectory)) {
        void this.emitDroppedEntries(entries);
        return;
      }
    }
    const list = event.dataTransfer?.files;
    if (!list?.length) {
      return;
    }
    this.emitFiltered([...list]);
  }

  /** "Browse Folder": every Excel/CSV file in the chosen folder (sub-folders included). */
  onPickFolder(event: Event): void {
    const input = event.target as HTMLInputElement;
    const files = [...(input.files ?? [])];
    if (files.length) {
      this.emitFolderFiles(files);
    }
    input.value = '';
  }

  private emitFolderFiles(files: File[]): void {
    // "~$name.xlsx" files are Excel's temporary lock files, not workbooks
    const { accepted } = filterUploadFiles(
      files.filter((f) => !f.name.startsWith('~$')),
      true,
    );
    if (accepted.length === 0) {
      this.rejectMessage.set(`No Excel or CSV files found in the folder. Use ${UPLOAD_FORMAT_HINT}.`);
      return;
    }
    this.rejectMessage.set(null);
    this.filesSelected.emit(accepted);
  }

  private async emitDroppedEntries(entries: FileSystemEntry[]): Promise<void> {
    try {
      const files: File[] = [];
      for (const entry of entries) {
        await this.collectFiles(entry, files);
      }
      this.emitFolderFiles(files);
    } catch {
      this.rejectMessage.set('The dropped folder could not be read. Try Browse Folder instead.');
    }
  }

  private async collectFiles(entry: FileSystemEntry, out: File[]): Promise<void> {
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
        await this.collectFiles(child, out);
      }
    }
  }

  onPick(event: Event): void {
    const input = event.target as HTMLInputElement;
    const files = [...(input.files ?? [])];
    if (files.length) {
      this.emitFiltered(this.folderMode() || this.multiple() ? files : [files[0]]);
    }
    input.value = '';
  }

  private emitFiltered(files: File[]): void {
    if (this.multiple() && !this.folderMode()) {
      const accepted = files.filter((f) => filterUploadFiles([f], false).accepted.length > 0);
      if (!accepted.length) {
        this.rejectMessage.set(`File type not accepted. Use ${UPLOAD_FORMAT_HINT}.`);
        return;
      }
      this.rejectMessage.set(null);
      this.filesSelected.emit(accepted);
      return;
    }
    const { accepted, rejected } = filterUploadFiles(files, this.folderMode(), this.allowPdf());
    if (rejected || accepted.length === 0) {
      this.rejectMessage.set(`File type not accepted. Use ${UPLOAD_FORMAT_HINT}.`);
      return;
    }
    this.rejectMessage.set(null);
    this.filesSelected.emit(accepted);
  }
}
