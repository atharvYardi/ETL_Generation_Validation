import { ChangeDetectionStrategy, Component, ElementRef, HostListener, afterNextRender, computed, input, output, signal, viewChild } from '@angular/core';
import { HELP_ARTICLES, HELP_HOME_ARTICLES, HELP_SECTIONS, HelpArticle, HelpBlock, RELEASE_NOTES } from './help-content';

const ICONS = {
  book: ['M4 19.5A2.5 2.5 0 0 1 6.5 17H20', 'M6.5 2H20v20H6.5A2.5 2.5 0 0 1 4 19.5v-15A2.5 2.5 0 0 1 6.5 2z'],
  megaphone: ['M3 11v2a1 1 0 0 0 1 1h2l5 4V6L6 10H4a1 1 0 0 0-1 1z', 'M15 9a4 4 0 0 1 0 6', 'M18 6a8 8 0 0 1 0 12'],
  search: ['M21 21l-4.3-4.3', 'M19 11a8 8 0 1 1-16 0 8 8 0 0 1 16 0z'],
  home: ['m3 9 9-7 9 7v11a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2z', 'M9 22V12h6v10'],
  doc: ['M15 2H6a2 2 0 0 0-2 2v16a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2V7Z', 'M14 2v4a2 2 0 0 0 2 2h4'],
  down: ['m6 9 6 6 6-6'],
  right: ['m9 6 6 6-6 6'],
  left: ['m15 18-6-6 6-6'],
  external: ['M15 3h6v6', 'M10 14 21 3', 'M18 13v6a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V8a2 2 0 0 1 2-2h6'],
  close: ['M18 6 6 18', 'm6 6 12 12'],
  share: ['M4 12v8a2 2 0 0 0 2 2h12a2 2 0 0 0 2-2v-8', 'M16 6l-4-4-4 4', 'M12 2v13'],
  print: ['M6 9V2h12v7', 'M6 18H4a2 2 0 0 1-2-2v-5a2 2 0 0 1 2-2h16a2 2 0 0 1 2 2v5a2 2 0 0 1-2 2h-2', 'M6 14h12v8H6z'],
  info: ['M22 12a10 10 0 1 1-20 0 10 10 0 0 1 20 0z', 'M12 16v-4', 'M12 8h.01'],
} as const;

type HelpIconName = keyof typeof ICONS;

/** Small outline icon for the Help window. */
@Component({
  selector: 'etl-help-icon',
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<svg [attr.width]="size()" [attr.height]="size()" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true">
    @for (d of paths(); track d) {
      <path [attr.d]="d" />
    }
  </svg>`,
  styles: `:host { display: inline-flex; flex: none; } svg { display: block; }`,
})
export class HelpIconComponent {
  readonly name = input.required<HelpIconName>();
  readonly size = input(18);
  protected readonly paths = computed(() => ICONS[this.name()]);
}

type View = { kind: 'home' } | { kind: 'article'; id: string };

/**
 * Help window of the header "?" button, laid out like the Compliance Manager help: blue title bar with enlarge and close,
 * Help / Release Updates tabs with a search box, a collapsible tree on the left and the "Related Articles" list or the open article on the right.
 */
@Component({
  selector: 'etl-help-dialog',
  imports: [HelpIconComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  templateUrl: './help-dialog.component.html',
  styleUrl: './help-dialog.component.scss',
})
export class HelpDialogComponent {
  /** Title of the tool shown in the title bar. */
  readonly appName = input('ETL Generation and Validation Tool');
  readonly closed = output<void>();

  protected readonly sections = HELP_SECTIONS;
  protected readonly release = RELEASE_NOTES;
  private readonly byId = new Map(HELP_ARTICLES.map((a) => [a.id, a]));

  protected readonly tab = signal<'help' | 'release'>('help');
  protected readonly view = signal<View>({ kind: 'home' });
  protected readonly query = signal('');
  protected readonly enlarged = signal(false);
  protected readonly navHidden = signal(false);
  protected readonly copied = signal(false);
  private readonly collapsed = signal<ReadonlySet<string>>(new Set());

  private readonly dialog = viewChild<ElementRef<HTMLElement>>('dialog');
  private readonly content = viewChild<ElementRef<HTMLElement>>('content');

  constructor() {
    afterNextRender(() => this.dialog()?.nativeElement.focus());
  }

  protected readonly article = computed<HelpArticle | null>(() => {
    const v = this.view();
    return v.kind === 'article' ? (this.byId.get(v.id) ?? null) : null;
  });

  /** Articles of the Related Articles list: the main ones, or the search matches while something is typed. */
  protected readonly listed = computed<HelpArticle[]>(() => {
    const q = this.query().trim().toLowerCase();
    if (!q) return HELP_HOME_ARTICLES.map((id) => this.byId.get(id)).filter((a): a is HelpArticle => !!a);
    return HELP_ARTICLES.filter((a) => `${a.title} ${a.section} ${this.textOf(a.blocks)}`.toLowerCase().includes(q));
  });

  protected articlesOf(articleIds: string[]): HelpArticle[] {
    return articleIds.map((id) => this.byId.get(id)).filter((a): a is HelpArticle => !!a);
  }

  protected isSectionOpen(id: string): boolean {
    return !this.collapsed().has(id);
  }

  protected toggleSection(id: string): void {
    this.collapsed.update((s) => {
      const next = new Set(s);
      if (next.has(id)) next.delete(id);
      else next.add(id);
      return next;
    });
  }

  protected isActive(id: string): boolean {
    const v = this.view();
    return v.kind === 'article' && v.id === id;
  }

  protected openArticle(id: string): void {
    this.tab.set('help');
    this.view.set({ kind: 'article', id });
    this.copied.set(false);
    this.content()?.nativeElement.scrollTo({ top: 0 });
  }

  protected goHome(): void {
    this.tab.set('help');
    this.view.set({ kind: 'home' });
    this.query.set('');
  }

  protected setQuery(value: string): void {
    this.query.set(value);
    if (value.trim()) {
      this.tab.set('help');
      this.view.set({ kind: 'home' });
    }
  }

  protected close(): void {
    this.closed.emit();
  }

  protected backdropClick(ev: MouseEvent): void {
    if (ev.target === ev.currentTarget) this.close();
  }

  @HostListener('document:keydown.escape')
  protected onEscape(): void {
    this.close();
  }

  /** The text of an article (for search, copy and print). */
  private textOf(blocks: HelpBlock[]): string {
    return blocks
      .map((b) => {
        switch (b.kind) {
          case 'steps':
            return [b.heading ?? '', ...b.items.map((i, n) => `${n + 1}. ${i.title}: ${i.text}`)].join('\n');
          case 'list':
            return b.items.map((i) => `- ${i}`).join('\n');
          default:
            return b.text;
        }
      })
      .join('\n');
  }

  protected async copyArticle(): Promise<void> {
    const a = this.article();
    if (!a) return;
    try {
      await navigator.clipboard.writeText(`${a.title}\n\n${this.textOf(a.blocks)}`);
      this.copied.set(true);
      setTimeout(() => this.copied.set(false), 2000);
    } catch {
      this.copied.set(false);
    }
  }

  protected print(): void {
    const el = this.content()?.nativeElement;
    if (!el) return;
    const w = window.open('', '_blank', 'width=800,height=700');
    if (!w) return;
    w.document.write(
      `<!doctype html><title>${this.appName()} Help</title><style>body{font:14px/1.5 Segoe UI,Arial,sans-serif;margin:24px;color:#212529}button,.tools{display:none}ol,ul{padding-left:1.2rem}</style>${el.innerHTML}`,
    );
    w.document.close();
    w.focus();
    w.print();
  }
}
