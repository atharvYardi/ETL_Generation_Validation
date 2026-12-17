import type { ValidationPlatformId } from './validation-platform.models';

export interface ValidationModuleDefinition {
  id: string;
  label: string;
  group: 'main' | 'tenant';
  sheet: 'Main_Filter' | 'Filter';
  enableRow: number;
  sourceLabel: string;
  sourceRow: number;
  sourceCol: 'D' | 'L';
  voyagerLabel: string;
  voyagerRow: number;
  voyagerCol: 'D' | 'L';
  extraSources?: { label: string; row: number; col: 'D' | 'L'; optional?: boolean }[];
}

/** Rows/columns mirror Aff_Implementation_Validation_Tool_RealPage.xlsm Filter / Main_Filter. */
export const REALPAGE_VALIDATION_MODULES: ValidationModuleDefinition[] = [
  {
    id: 'property',
    label: 'Property',
    group: 'main',
    sheet: 'Main_Filter',
    enableRow: 5,
    sourceLabel: 'Property Matrix Folder',
    sourceRow: 5,
    sourceCol: 'D',
    voyagerLabel: 'Property Report',
    voyagerRow: 5,
    voyagerCol: 'L',
  },
  {
    id: 'building',
    label: 'Building',
    group: 'main',
    sheet: 'Main_Filter',
    enableRow: 8,
    sourceLabel: 'Compliance Workbook Folder',
    sourceRow: 8,
    sourceCol: 'D',
    voyagerLabel: 'Affordable Building Information Report',
    voyagerRow: 8,
    voyagerCol: 'L',
  },
  {
    id: 'unit-type',
    label: 'Unit Type',
    group: 'main',
    sheet: 'Main_Filter',
    enableRow: 11,
    sourceLabel: 'Property Matrix Folder',
    sourceRow: 11,
    sourceCol: 'D',
    voyagerLabel: 'Voyager Unit Type Report',
    voyagerRow: 11,
    voyagerCol: 'L',
    extraSources: [{ label: 'Compliance Workbook Folder', row: 14, col: 'D' }],
  },
  {
    id: 'unit',
    label: 'Unit',
    group: 'main',
    sheet: 'Filter',
    enableRow: 8,
    sourceLabel: 'Compliance Workbook',
    sourceRow: 8,
    sourceCol: 'D',
    voyagerLabel: 'Voyager Unit Directory Report',
    voyagerRow: 8,
    voyagerCol: 'L',
  },
  {
    id: 'resident',
    label: 'Resident',
    group: 'tenant',
    sheet: 'Filter',
    enableRow: 11,
    sourceLabel: 'Rent Roll Report',
    sourceRow: 11,
    sourceCol: 'D',
    voyagerLabel: 'Voyager Resident Directory Report',
    voyagerRow: 11,
    voyagerCol: 'L',
    extraSources: [{ label: 'Contact Level Report', row: 14, col: 'D' }],
  },
  {
    id: 'roommate',
    label: 'Roommate',
    group: 'tenant',
    sheet: 'Filter',
    enableRow: 17,
    sourceLabel: 'Contact Level Report',
    sourceRow: 17,
    sourceCol: 'D',
    voyagerLabel: 'Voyager Roommate Directory Report',
    voyagerRow: 17,
    voyagerCol: 'L',
  },
  {
    id: 'lease-charges',
    label: 'Lease Charges',
    group: 'tenant',
    sheet: 'Filter',
    enableRow: 20,
    sourceLabel: 'Rent Roll Report',
    sourceRow: 20,
    sourceCol: 'D',
    voyagerLabel: 'Voyager Rent Roll with Lease Charges Report',
    voyagerRow: 20,
    voyagerCol: 'L',
  },
  {
    id: 'security-deposit',
    label: 'Security Deposit',
    group: 'tenant',
    sheet: 'Filter',
    enableRow: 26,
    sourceLabel: 'Deposits On Hand Report',
    sourceRow: 26,
    sourceCol: 'D',
    voyagerLabel: 'Voyager Security Deposit Activity Report',
    voyagerRow: 26,
    voyagerCol: 'L',
  },
  {
    id: 'charge-prepay',
    label: 'Charge & Prepay',
    group: 'tenant',
    sheet: 'Filter',
    enableRow: 29,
    sourceLabel: 'A/R Aging Report',
    sourceRow: 29,
    sourceCol: 'D',
    voyagerLabel: 'Affordable Aging Detail Report',
    voyagerRow: 29,
    voyagerCol: 'L',
  },
];

/** Same layout as Real Page; labels match Aff_Implementation_Validation_Tool - MRI Boston Post.xlsm. */
export const BOSTONPOST_VALIDATION_MODULES: ValidationModuleDefinition[] = REALPAGE_VALIDATION_MODULES.map((m) => {
  switch (m.id) {
    case 'building':
      return { ...m, sourceLabel: 'Complaince Workbook Folder' };
    case 'unit':
      return { ...m, sourceLabel: 'Complaince Workbook' };
    case 'resident':
      return {
        ...m,
        extraSources: [{ label: 'All Active Resident Report', row: 14, col: 'D' }],
      };
    case 'roommate':
      return { ...m, sourceLabel: 'All Active Resident Report' };
    default:
      return { ...m };
  }
});

/** @deprecated Use validationModulesForPlatform() so Boston Post labels stay correct. */
export const VALIDATION_MODULES = REALPAGE_VALIDATION_MODULES;

export function validationModulesForPlatform(platformId: ValidationPlatformId): ValidationModuleDefinition[] {
  return platformId === 'bostonpost' ? BOSTONPOST_VALIDATION_MODULES : REALPAGE_VALIDATION_MODULES;
}
