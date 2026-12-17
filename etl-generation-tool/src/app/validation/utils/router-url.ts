import { Signal, inject } from '@angular/core';
import { toSignal } from '@angular/core/rxjs-interop';
import { NavigationEnd, Router } from '@angular/router';
import { filter, map, startWith } from 'rxjs';

/** The Validation Tool lives under `/validation` inside the ETL Generation Tool. */
export const VALIDATION_BASE = '/validation';

/** Path without query/fragment and without the `/validation` prefix, so the tool's own checks (`/setup/...`, `/results/...`) work unchanged. */
function pathOnly(url: string): string {
  const p = url.split('?')[0]?.split('#')[0] ?? '';
  if (p === VALIDATION_BASE) {
    return '/';
  }
  return p.startsWith(`${VALIDATION_BASE}/`) ? p.slice(VALIDATION_BASE.length) : p;
}

/** Current route path (no query/fragment, relative to /validation) as a signal, so OnPush components can react to navigation. */
export function currentPathSignal(): Signal<string> {
  const router = inject(Router);
  const initial = pathOnly(router.url);
  return toSignal(
    router.events.pipe(
      filter((e): e is NavigationEnd => e instanceof NavigationEnd),
      map((e) => pathOnly(e.urlAfterRedirects)),
      startWith(initial),
    ),
    { initialValue: initial },
  );
}
