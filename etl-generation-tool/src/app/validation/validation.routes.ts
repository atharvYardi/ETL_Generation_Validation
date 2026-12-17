import { inject } from '@angular/core';
import { ActivatedRouteSnapshot, ResolveFn, Routes } from '@angular/router';
import { validationModulesForPlatform } from './models/module-definitions';
import { ValidationPlatformService } from './services/validation-platform.service';
import { ValidationDashboardComponent } from './components/validation-dashboard/validation-dashboard.component';

import { dataReadyGuard } from './guards/data-ready.guard';

const APP_TITLE = 'Affordable Implementation Validation';

/** Tab title such as "Resident · Setup – Affordable Implementation Validation". */
function moduleTitle(section: string): ResolveFn<string> {
  return (route: ActivatedRouteSnapshot) => {
    const id = route.paramMap.get('moduleId') ?? '';
    const platformId = inject(ValidationPlatformService).platformId();
    const label = validationModulesForPlatform(platformId).find((m) => m.id === id)?.label ?? id;
    return `${label} · ${section} – ${APP_TITLE}`;
  };
}

/**
 * Routes of the Validation Tool (a copy of the standalone tool's routes), mounted under `/validation` of the ETL Generation Tool.
 * Same pages, same guard, same redirects; only the URL prefix is new.
 */
export const VALIDATION_ROUTES: Routes = [
  {
    path: '',
    component: ValidationDashboardComponent,
    children: [
      // The tool opens on Data Setup: the shared files are uploaded once, here.
      { path: '', redirectTo: 'data-setup', pathMatch: 'full' },
      {
        path: 'data-setup',
        title: `Data Setup – ${APP_TITLE}`,
        loadComponent: () => import('./components/data-setup-page/data-setup-page.component').then((m) => m.DataSetupPageComponent),
      },
      // Everything below needs the shared files; the guard sends the user back to Data Setup otherwise.
      {
        path: '',
        canActivateChild: [dataReadyGuard],
        children: [
          {
            path: 'home',
            title: `Overview – ${APP_TITLE}`,
            loadComponent: () => import('./components/home-page/home-page.component').then((m) => m.HomePageComponent),
          },
          { path: 'setup', redirectTo: 'setup/property', pathMatch: 'full' },
          {
            path: 'setup/:moduleId',
            title: moduleTitle('Setup'),
            loadComponent: () => import('./components/setup-module-page/setup-module-page.component').then((m) => m.SetupModulePageComponent),
          },
          { path: 'results', redirectTo: 'results/property', pathMatch: 'full' },
          {
            path: 'results/client-validation-report',
            title: `Client Validation Report – ${APP_TITLE}`,
            loadComponent: () =>
              import('./components/client-validation-report-page/client-validation-report-page.component').then((m) => m.ClientValidationReportPageComponent),
          },
          {
            path: 'results/:moduleId',
            title: moduleTitle('Results'),
            loadComponent: () =>
              import('./components/validation-results-page/validation-results-page.component').then((m) => m.ValidationResultsPageComponent),
          },
          { path: 'batch', redirectTo: 'setup/property', pathMatch: 'full' },
        ],
      },
      { path: '**', redirectTo: 'data-setup' },
    ],
  },
];
