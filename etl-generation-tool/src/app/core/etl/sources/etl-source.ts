/**
 * ETL Source: which macro workbook the tool reproduces.
 * - `mri-boston-post` : "Aff Implementation Tool - MRI Boston Post.xlsm" (the original port, unchanged).
 * - `realpage`        : "Aff Implementation Tool_RealPage.xlsm".
 * The two implementations are independent: a run executes only the service of the selected source.
 */
export type EtlSource = 'mri-boston-post' | 'realpage';

export interface EtlSourceInfo {
  id: EtlSource;
  /** Label of the selector option. */
  label: string;
  /** Workbook the source reproduces. */
  workbook: string;
}

export const ETL_SOURCES: readonly EtlSourceInfo[] = [
  { id: 'mri-boston-post', label: 'MRI BostonPost', workbook: 'Aff Implementation Tool - MRI Boston Post.xlsm' },
  { id: 'realpage', label: 'RealPage', workbook: 'Aff Implementation Tool_RealPage.xlsm' },
];

export const DEFAULT_ETL_SOURCE: EtlSource = 'mri-boston-post';

export function isEtlSource(v: unknown): v is EtlSource {
  return v === 'mri-boston-post' || v === 'realpage';
}

export function etlSourceInfo(id: EtlSource | undefined): EtlSourceInfo {
  return ETL_SOURCES.find((s) => s.id === (id ?? DEFAULT_ETL_SOURCE)) ?? ETL_SOURCES[0];
}
