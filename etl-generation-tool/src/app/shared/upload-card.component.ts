import { ChangeDetectionStrategy, Component, ElementRef, computed, inject, input, output, signal, viewChild } from '@angular/core';
import { isWorkbookName } from '../core/etl/etl-engine';
import { ModuleInputDef } from '../core/models/etl.models';
import { FolderService } from '../core/services/folder.service';

export interface PickedInput {
  /** The complete list for the input (new files already merged with the earlier ones). */
  files: File[];
  name: string;
}

const fileKey = (f: File) => `${f.name}|${f.size}|${f.lastModified}`;

/**
 * Workbook upload in the Compliance Manager style. Every input takes many files (drag and drop, "Select files", or a folder):
 * - files are ADDED to the ones already chosen (the same file twice is ignored), so earlier files are never overwritten;
 * - picking a folder replaces the list with that folder's workbooks (`Dir(folder\*.xls*)`: direct children only);
 * - each file can be removed on its own, or Clear removes them all.
 */
@Component({
  selector: 'etl-upload-card',
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `
    @if (variant() === 'large') {
      <!-- Dashboard look: a large drop area, same behaviour as the standard card -->
      <div class="drop cafe-dropzone" [class.cafe-dropzone--over]="over()" [class.cafe-dropzone--filled]="count() > 0" [class.over]="over()" [class.has-files]="count() > 0"
           (dragover)="$event.preventDefault(); over.set(true)" (dragleave)="over.set(false)" (drop)="onDrop($event)">
        <span class="drop-icon" aria-hidden="true">{{ def().folder ? '📁' : '📄' }}</span>
        <p class="drop-title">{{ def().label }} @if (def().required) { <span class="req">*</span> }</p>
        <p class="muted drop-help">Drag files here or click Browse</p>
        <div class="drop-actions">
          @if (def().folder) {
            <button type="button" class="btn btn-primary btn-sm" (click)="chooseFolder()" [disabled]="disabled()">Browse Folder</button>
          }
          <button type="button" class="btn btn-outline btn-sm" (click)="chooseFiles()" [disabled]="disabled()">Browse Files</button>
          @if (count() > 0) {
            <button type="button" class="btn btn-ghost btn-sm" (click)="clear()" [disabled]="disabled()">Clear</button>
          }
        </div>
        @if (count() > 0) {
          <p class="upload-summary drop-summary">
            <span class="chip chip-ready">{{ count() }} workbook{{ count() === 1 ? '' : 's' }} selected</span>
            @if (name()) { <span class="muted">{{ name() }}</span> }
            @if (ignored() > 0) { <span class="muted">({{ ignored() }} non-Excel file(s) ignored)</span> }
          </p>
          <ul class="upload-names drop-names">
            @for (f of workbooks(); track key(f)) {
              <li>
                <span class="fname" [title]="f.name">{{ f.name }}</span>
                <button type="button" class="rm" [disabled]="disabled()" [attr.aria-label]="'Remove ' + f.name" (click)="remove(f)">×</button>
              </li>
            }
          </ul>
        } @else if (ignored() > 0) {
          <p class="upload-empty warn">{{ ignored() }} file(s) selected, but none is an Excel workbook (.xls, .xlsx, .xlsm).</p>
        }
      </div>
    } @else {
    <div class="upload" [class.over]="over()" [class.has-files]="count() > 0"
         (dragover)="$event.preventDefault(); over.set(true)" (dragleave)="over.set(false)" (drop)="onDrop($event)">
      <div class="upload-head">
        <div>
          <p class="upload-label">{{ def().label }} @if (def().required) { <span class="req">*</span> } </p>
        </div>
        <div class="row-actions">
          @if (count() > 0) {
            <button type="button" class="btn btn-ghost btn-sm" (click)="clear()" [disabled]="disabled()">Clear</button>
          }
          @if (def().folder || allowFolder()) {
            <button type="button" class="btn btn-outline btn-sm" (click)="chooseFolder()" [disabled]="disabled()">Select folder</button>
          }
          <button type="button" class="btn btn-outline btn-sm" (click)="chooseFiles()" [disabled]="disabled()">
            {{ count() > 0 ? 'Add files' : 'Select files' }}
          </button>
        </div>
      </div>

      @if (allowFolder()) {
        <!-- the folder this upload was loaded from (browsers only give the folder name, never the full path) -->
        @if (folderName(); as fn) {
          <p class="upload-folder" role="status"><span class="muted">Selected folder:</span> <strong [title]="fn">{{ fn }}</strong></p>
        } @else {
          <p class="upload-folder muted">No folder selected.</p>
        }
      }

      @if (count() > 0) {
        <p class="upload-summary">
          <span class="chip chip-ready">{{ count() }} workbook{{ count() === 1 ? '' : 's' }} selected</span>
          @if (name() && !(allowFolder() && folderName())) { <span class="muted">{{ name() }}</span> }
          @if (ignored() > 0) { <span class="muted">({{ ignored() }} non-Excel file(s) ignored)</span> }
        </p>
        <ul class="upload-names">
          @for (f of workbooks(); track key(f)) {
            <li>
              <span class="fname" [title]="f.name">{{ f.name }}</span>
              <button type="button" class="rm" [disabled]="disabled()" [attr.aria-label]="'Remove ' + f.name" (click)="remove(f)">×</button>
            </li>
          }
        </ul>
      } @else {
        @if (ignored() > 0) {
          <p class="upload-empty warn">{{ ignored() }} file(s) selected, but none is an Excel workbook (.xls, .xlsx, .xlsm).</p>
        }
      }
    </div>
    }

    <input #folderInput type="file" class="visually-hidden" webkitdirectory multiple (change)="onFolderInput($event)" />
    <input #fileInput type="file" class="visually-hidden" multiple accept=".xls,.xlsx,.xlsm,.xlsb" (change)="onFileInput($event)" />
  `,
  styles: `
    :host { display: block; min-width: 0; }
    .upload, .drop { height: 100%; box-sizing: border-box; }
    .upload {
      border: 1px dashed var(--control-border);
      border-radius: var(--radius-card);
      padding: 0.9rem 1rem;
      background: var(--surface-muted);
      transition: border-color 0.12s, background 0.12s;
    }
    .upload.over { border-color: var(--primary); background: var(--nav-active-bg); }
    .upload.has-files { border-style: solid; border-color: var(--border-color); background: #fff; }
    .upload-head { display: flex; align-items: center; justify-content: space-between; gap: 0.5rem 1rem; flex-wrap: wrap; }
    .upload-head > div:first-child { min-width: 0; }
    .upload-label { font-weight: var(--font-weight-bold); line-height: 1.4; }
    .req { color: var(--danger); }
    .upload-folder { margin: 0.5rem 0 0; font-size: var(--font-size-small); overflow-wrap: anywhere; }
    .upload-hint, .upload-empty { font-size: var(--font-size-small); margin-top: 0.15rem; }
    .upload-empty.warn { color: var(--danger); }
    .upload-summary { display: flex; flex-wrap: wrap; gap: 0.5rem; align-items: center; margin-top: 0.6rem; font-size: var(--font-size-body); }
    .upload-names { margin: 0.4rem 0 0; padding: 0; list-style: none; font-size: var(--font-size-small); color: var(--body-color); max-height: 9rem; overflow: auto; display: grid; grid-template-columns: repeat(auto-fill, minmax(min(100%, 16rem), 1fr)); gap: 0.1rem 1rem; }
    .upload-names li { display: flex; align-items: center; justify-content: space-between; gap: 0.4rem; min-width: 0; }
    .fname { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
    .rm { border: 0; background: transparent; color: var(--text-muted); cursor: pointer; font-size: 1rem; line-height: 1; padding: 0 0.25rem; }
    .rm:hover:not(:disabled) { color: var(--danger); }
    .rm:focus-visible { outline: 0; box-shadow: var(--focus-ring); border-radius: var(--radius-control); }

    /* large variant (Dashboard) */
    .drop {
      display: flex; flex-direction: column; align-items: center; text-align: center;
      min-height: clamp(11rem, 24vh, 15rem); padding: clamp(1rem, 3vw, 1.75rem) clamp(0.85rem, 2.5vw, 1.5rem); justify-content: center;
      border: 2px dashed var(--control-border); border-radius: var(--radius-card); background: var(--surface-muted);
      transition: border-color 0.12s, background 0.12s, box-shadow 0.12s;
    }
    .drop:hover { border-color: var(--primary); background: var(--nav-active-bg); }
    .drop.over { border-color: var(--primary); background: var(--nav-active-bg); box-shadow: var(--focus-ring); }
    .drop.has-files { border-style: solid; border-color: var(--border-color); background: #fff; }
    .drop-icon {
      display: inline-flex; align-items: center; justify-content: center;
      width: 3.25rem; height: 3.25rem; border-radius: var(--radius-card); font-size: 1.6rem;
      background: var(--nav-active-bg); margin-bottom: 0.85rem;
    }
    .drop-title { font-size: var(--font-size-tile-title); font-weight: var(--font-weight-bold); line-height: 1.75; color: rgba(0, 0, 0, 0.87); }
    .drop-help { margin-top: 0.25rem; font-size: var(--font-size-body); }
    .drop-actions { display: flex; flex-wrap: wrap; justify-content: center; gap: 0.6rem; margin-top: 1.1rem; }
    .drop-summary { justify-content: center; margin-top: 1rem; }
    .drop-names { width: 100%; text-align: left; max-height: 7rem; }
  `,
})
export class UploadCardComponent {
  private readonly folders = inject(FolderService);

  readonly def = input.required<ModuleInputDef>();
  readonly files = input<File[]>([]);
  readonly name = input('');
  readonly disabled = input(false);
  /** 'large' = the big Dashboard drop area; the behaviour is the same. */
  readonly variant = input<'default' | 'large'>('default');
  /** Adds a "Select folder" button (and the selected folder's name) to an upload that is otherwise files only. */
  readonly allowFolder = input(false);
  readonly picked = output<PickedInput>();
  /** Name of the folder the files came from ("Folder: b09" is how a folder pick names its files). */
  protected readonly folderName = computed(() => (this.name().startsWith('Folder: ') ? this.name().slice('Folder: '.length) : ''));
  readonly cleared = output<void>();

  private readonly folderInput = viewChild<ElementRef<HTMLInputElement>>('folderInput');
  private readonly fileInput = viewChild<ElementRef<HTMLInputElement>>('fileInput');
  protected readonly over = signal(false);
  protected readonly workbooks = computed(() => this.files().filter((f) => isWorkbookName(f.name)));
  protected readonly count = computed(() => this.workbooks().length);
  protected readonly ignored = computed(() => this.files().length - this.workbooks().length);

  protected key(f: File): string {
    return fileKey(f);
  }

  /** Earlier files first, new ones appended; a file already present (same name, size and date) is not added twice. */
  private add(incoming: File[]): void {
    if (incoming.length === 0) return;
    const seen = new Set(this.files().map(fileKey));
    const merged = [...this.files()];
    let added = 0;
    for (const f of incoming) {
      if (seen.has(fileKey(f))) continue;
      seen.add(fileKey(f));
      merged.push(f);
      added++;
    }
    if (added === 0) return;
    const n = merged.filter((f) => isWorkbookName(f.name)).length;
    this.picked.emit({ files: merged, name: n === 1 ? (merged.find((f) => isWorkbookName(f.name))?.name ?? '') : '' });
  }

  protected remove(f: File): void {
    const rest = this.files().filter((x) => fileKey(x) !== fileKey(f));
    if (rest.filter((x) => isWorkbookName(x.name)).length === 0) this.cleared.emit();
    else this.picked.emit({ files: rest, name: '' });
  }

  protected clear(): void {
    this.cleared.emit();
  }

  protected async chooseFolder(): Promise<void> {
    if (this.folders.supported) {
      const picked = await this.folders.pickInputFolder();
      if (picked) this.picked.emit({ files: picked.files, name: `Folder: ${picked.name}` });
      return;
    }
    this.folderInput()?.nativeElement.click();
  }

  protected chooseFiles(): void {
    this.fileInput()?.nativeElement.click();
  }

  protected onFolderInput(ev: Event): void {
    const input = ev.target as HTMLInputElement;
    const all = Array.from(input.files ?? []);
    // direct children only (relative path = "<folder>/<file>")
    const direct = all.filter((f) => (f.webkitRelativePath || '').split('/').length === 2);
    const folderName = all[0]?.webkitRelativePath.split('/')[0] ?? 'folder';
    if (direct.length) this.picked.emit({ files: direct, name: `Folder: ${folderName}` });
    input.value = '';
  }

  protected onFileInput(ev: Event): void {
    const input = ev.target as HTMLInputElement;
    this.add(Array.from(input.files ?? []));
    input.value = '';
  }

  protected onDrop(ev: DragEvent): void {
    ev.preventDefault();
    this.over.set(false);
    this.add(Array.from(ev.dataTransfer?.files ?? []));
  }
}
