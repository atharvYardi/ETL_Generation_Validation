import { ChangeDetectionStrategy, Component, HostListener, computed, effect, inject, signal } from '@angular/core';
import { toSignal } from '@angular/core/rxjs-interop';
import { NavigationEnd, Router, RouterLink, RouterLinkActive, RouterOutlet } from '@angular/router';
import { filter, map, startWith } from 'rxjs';
import { ValidationSidebarComponent } from '../validation/components/validation-sidebar/validation-sidebar.component';
import { ValidationHeaderControlsComponent } from '../validation/components/validation-header-controls/validation-header-controls.component';
import { AppIconComponent, moduleIconName, type IconName } from '../validation/shared/icon.component';
import { MODULES } from '../core/etl/module-registry';
import { validationModulesForPlatform } from '../validation/models/module-definitions';
import { ValidationPlatformService } from '../validation/services/validation-platform.service';
import { ModuleDef } from '../core/models/etl.models';
import { isEtlSource } from '../core/etl/sources/etl-source';
import { EtlSourceService } from '../core/services/etl-source.service';
import { EtlStateService } from '../core/services/etl-state.service';
import { moduleNavDot, NAV_DOT_TITLE, type ModuleNavDot } from './shell-nav-dot';
import { HelpDialogComponent } from './help-dialog.component';

function isValidationUrl(url: string): boolean {
  return /^\/validation(?:[/?#]|$)/.test(url);
}

interface NavGroup {
  label: string;
  icon: IconName;
  items: ModuleDef[];
}

@Component({
  selector: 'etl-shell',
  // ValidationSidebarComponent is only used inside @defer in the template, so the Validation Tool is loaded when it is first opened
  imports: [RouterLink, RouterLinkActive, RouterOutlet, ValidationSidebarComponent, ValidationHeaderControlsComponent, AppIconComponent, HelpDialogComponent],
  changeDetection: ChangeDetectionStrategy.Default,
  templateUrl: './shell.component.html',
  styleUrl: './shell.component.scss',
})
export class ShellComponent {
  protected readonly state = inject(EtlStateService);
  private readonly router = inject(Router);

  /** True while the Validation Tool (/validation/...) is open: the sidebar then shows the Validation navigation instead of the ETL one. */
  protected readonly inValidation = toSignal(
    this.router.events.pipe(
      filter((e): e is NavigationEnd => e instanceof NavigationEnd),
      map((e) => isValidationUrl(e.urlAfterRedirects)),
      startWith(isValidationUrl(this.router.url)),
    ),
    { initialValue: isValidationUrl(this.router.url) },
  );

  private readonly platform = inject(ValidationPlatformService);

  /** Path of the current page without query / fragment. */
  private readonly path = toSignal(
    this.router.events.pipe(
      filter((e): e is NavigationEnd => e instanceof NavigationEnd),
      map((e) => e.urlAfterRedirects.split(/[?#]/)[0]),
      startWith(this.router.url.split(/[?#]/)[0]),
    ),
    { initialValue: this.router.url.split(/[?#]/)[0] },
  );

  /** Breadcrumb under the header: Home / tool / page, for both tools. The last entry is the open page. */
  protected readonly crumbs = computed<{ label: string; link?: string }[]>(() => {
    const path = this.path();
    const out: { label: string; link?: string }[] = [{ label: 'Home', link: '/home' }];
    if (!this.inValidation()) {
      out.push({ label: 'ETL Generation', link: '/home' });
      const mod = /^\/modules\/([^/]+)/.exec(path);
      if (mod) {
        const m = MODULES.find((x) => x.id === decodeURIComponent(mod[1]));
        out.push({ label: m ? m.title : 'Module' });
      } else if (path.startsWith('/coa-mapping')) out.push({ label: 'COA Mapping' });
      else if (path.startsWith('/mappings')) out.push({ label: 'Source to Voyager Mapping' });
      else if (path.startsWith('/layout-mapping')) out.push({ label: 'Layout Mapping' });
      else if (path.startsWith('/errors')) out.push({ label: 'Error Tracking' });
      else out.push({ label: 'Dashboard' });
      return out;
    }

    out.push({ label: 'Validation', link: '/validation' });
    const rest = path.replace(/^\/validation\/?/, '');
    const moduleLabel = (id: string): string =>
      validationModulesForPlatform(this.platform.platformId()).find((m) => m.id === id)?.label ?? id;
    const setup = /^setup\/([^/]+)/.exec(rest);
    const results = /^results\/([^/]+)/.exec(rest);
    if (setup) {
      const id = decodeURIComponent(setup[1]);
      out.push({ label: moduleLabel(id), link: `/validation/setup/${id}` }, { label: 'Upload & validate' });
    } else if (results && results[1] === 'client-validation-report') {
      out.push({ label: 'Overview', link: '/validation/home' }, { label: 'Client Validation Report' });
    } else if (results) {
      const id = decodeURIComponent(results[1]);
      out.push({ label: moduleLabel(id), link: `/validation/setup/${id}` }, { label: 'Results' });
    } else if (rest.startsWith('home')) out.push({ label: 'Overview' });
    else out.push({ label: 'Data Setup' });
    return out;
  });

  protected readonly activeTool = computed<'generation' | 'validation'>(() => (this.inValidation() ? 'validation' : 'generation'));

  protected readonly tools: readonly { id: 'generation' | 'validation'; label: string; url: string }[] = [
    { id: 'generation', label: 'ETL Generation', url: '/home' },
    { id: 'validation', label: 'ETL Validation', url: '/validation' },
  ];
  protected readonly activeToolLabel = computed(() => this.tools.find((t) => t.id === this.activeTool())?.label ?? '');

  /** The Help window (header "?" button) is open. */
  protected readonly helpOpen = signal(false);

  protected openHelp(): void {
    this.toolOpen.set(false);
    this.toolFlyout.set(null);
    this.helpOpen.set(true);
  }

  /** The Tool menu of the header is open. */
  protected readonly toolOpen = signal(false);

  /** Which tool row shows the ETL source flyout (Compliance Manager sub-menu). */
  protected readonly toolFlyout = signal<'generation' | 'validation' | null>(null);

  protected toggleToolMenu(event: Event): void {
    event.stopPropagation();
    this.toolOpen.update((o) => {
      if (o) {
        this.toolFlyout.set(null);
        return false;
      }
      this.toolFlyout.set(this.activeTool());
      return true;
    });
  }

  protected isToolSourceActive(tool: 'generation' | 'validation', sourceId: string): boolean {
    return this.activeTool() === tool && this.sourceSvc.source() === sourceId;
  }

  /** Pick tool + macro workbook (RealPage / MRI BostonPost) in one step. */
  protected chooseToolAndSource(tool: 'generation' | 'validation', sourceId: string): void {
    if (!isEtlSource(sourceId)) {
      return;
    }
    let switched = false;
    if (sourceId !== this.sourceSvc.source()) {
      this.announceSwitch();
      this.sourceSvc.set(sourceId);
      switched = true;
    }
    const url = tool === 'generation' ? '/home' : '/validation';
    if (tool !== this.activeTool()) {
      if (!switched) {
        this.announceSwitch();
      }
      void this.router.navigateByUrl(url);
    }
    this.toolOpen.set(false);
    this.toolFlyout.set(null);
  }

  /** 0 = idle; 1 / 2 alternate so the quick fade-in restarts on every tool or source change. */
  protected readonly fade = signal<0 | 1 | 2>(0);

  private announceSwitch(): void {
    this.fade.update((f) => (f === 1 ? 2 : 1));
  }

  protected readonly groups: NavGroup[] = [
    { label: 'Property & Setup', icon: 'layers', items: MODULES.filter((m) => ['A', 'B', 'C', 'D', 'E', 'F', 'G'].includes(m.letter)) },
    { label: 'Resident', icon: 'home', items: MODULES.filter((m) => ['H', 'I'].includes(m.letter)) },
    { label: 'Financial', icon: 'receipt', items: MODULES.filter((m) => ['J', 'K', 'L'].includes(m.letter)) },
  ];

  /** Sidebar groups expanded with the arrow (empty = all collapsed, like Compliance Manager on first open). */
  private readonly expandedNavGroups = signal<ReadonlySet<string>>(new Set());

  constructor() {
    effect(() => {
      this.inValidation();
      this.collapseAllNavGroups();
    });
  }

  protected isOpen(label: string): boolean {
    return this.expandedNavGroups().has(label);
  }

  protected toggle(label: string): void {
    this.expandedNavGroups.update((s) => {
      const next = new Set(s);
      if (next.has(label)) next.delete(label);
      else next.add(label);
      return next;
    });
  }

  private collapseAllNavGroups(): void {
    this.expandedNavGroups.set(new Set());
  }

  protected readonly sourceSvc = inject(EtlSourceService);

  /** The ETL Source menu of the header is open. */
  protected readonly sourceOpen = signal(false);

  protected toggleSourceMenu(): void {
    this.toolOpen.set(false);
    this.sourceOpen.update((o) => !o);
  }

  protected chooseSource(id: string): void {
    if (isEtlSource(id) && id !== this.sourceSvc.source()) {
      this.announceSwitch();
      this.sourceSvc.set(id);
    }
    this.sourceOpen.set(false);
  }

  /** A click anywhere else, or Escape, closes the menu. */
  @HostListener('document:click')
  @HostListener('document:keydown.escape')
  protected closeSourceMenu(): void {
    if (this.sourceOpen()) this.sourceOpen.set(false);
    if (this.toolOpen()) this.toolOpen.set(false);
  }

  /** Outline icon of a module in the sidebar (the same set the Validation sidebar uses). */
  protected iconFor(moduleId: string): IconName {
    return moduleIconName(moduleId);
  }

  protected readonly errorCount = computed(() => this.state.allErrors().length);

  /** Per-module sidebar status; recomputes when any module run finishes so OnPush sidebar stays in sync. */
  protected readonly navDots = computed(() => {
    const mods = this.state.modules();
    const out: Record<string, ModuleNavDot> = {};
    for (const m of MODULES) {
      out[m.id] = moduleNavDot(mods[m.id]);
    }
    return out;
  });

  protected navDotTitle(moduleId: string, planned: boolean): string {
    if (planned) return 'Port pending';
    return NAV_DOT_TITLE[this.navDots()[moduleId] ?? 'idle'];
  }
}