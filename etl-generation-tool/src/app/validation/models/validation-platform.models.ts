export type ValidationPlatformId = 'realpage' | 'bostonpost';

export interface ValidationPlatformDefinition {
  id: ValidationPlatformId;
  label: string;
  description: string;
  /** Path under `public/` for workbook-template.json */
  templateAssetPath: string;
  /** When false, setup shows guidance until Boston Post template is added. */
  templateReady: boolean;
  versionLabel: string;
}

export const VALIDATION_PLATFORMS: ValidationPlatformDefinition[] = [
  {
    id: 'realpage',
    label: 'Real Page',
    description: 'Aff_Implementation_Validation_Tool_RealPage.xlsm — finalized client workflow.',
    templateAssetPath: 'assets/validation/platforms/realpage/workbook-template.json',
    templateReady: true,
    versionLabel: 'VERSION | 10-Oct-2026',
  },
  {
    id: 'bostonpost',
    label: 'Boston Post',
    description: 'Aff_Implementation_Validation_Tool - MRI Boston Post.xlsm — finalized client workflow.',
    templateAssetPath: 'assets/validation/platforms/bostonpost/workbook-template.json',
    templateReady: true,
    versionLabel: 'VERSION | 10-Oct-2026',
  },
];
