import { Routes } from '@angular/router';

export const routes: Routes = [
  {
    path: '',
    loadComponent: () => import('./layout/shell.component').then((m) => m.ShellComponent),
    children: [
      { path: '', pathMatch: 'full', redirectTo: 'home' },
      { path: 'home', loadComponent: () => import('./features/home/home.component').then((m) => m.HomeComponent), title: 'ETL Generation and Validation Tool' },
      { path: 'modules/:id', loadComponent: () => import('./features/module/module-page.component').then((m) => m.ModulePageComponent) },
      { path: 'mappings', loadComponent: () => import('./features/mappings/mappings.component').then((m) => m.MappingsComponent), title: 'Source to Voyager Mapping' },
      { path: 'coa-mapping', loadComponent: () => import('./features/coa/coa-mapping.component').then((m) => m.CoaMappingComponent), title: 'COA Mapping' },
      { path: 'layout-mapping', loadComponent: () => import('./features/layout/layout-mapping.component').then((m) => m.LayoutMappingComponent), title: 'Layout Mapping' },
      { path: 'errors', loadComponent: () => import('./features/errors/error-tracking.component').then((m) => m.ErrorTrackingComponent), title: 'Error Tracking' },
      // The Validation Tool (a copy of the standalone tool), opened from "Tool > Validation" in the sidebar
      { path: 'validation', loadChildren: () => import('./validation/validation.routes').then((m) => m.VALIDATION_ROUTES) },
      { path: '**', redirectTo: 'home' }, // also catches an old /downloads link: it goes to the Dashboard
    ],
  },
];
