import { ErrorEntry } from '../../models/etl.models';
import { BuildContext, propertyFromFileName } from '../property-lookup';
import { vbaTrim } from '../vba-helpers';

/**
 * Property Code of a report file (the macros read it from a filter cell: Security Deposit!C11, Resident_Filter!E22, ...).
 * In the tool every report carries its own property: the code in its file name / the Property Matrix lookup, or - when exactly one
 * report is loaded and its name does not tell - the "Property Code" setting. Null (an issue is reported) when it cannot be told.
 */
export function resolveReportProperty(
  fileName: string,
  ctx: BuildContext | undefined,
  fileCount: number,
  sheet: string,
  log: string[],
  issues: ErrorEntry[],
): string | null {
  const manual = vbaTrim(ctx?.options?.values?.['propertyCode'] ?? '');
  if (fileCount === 1 && manual !== '') return manual;
  const fromName = propertyFromFileName(fileName, ctx?.lookup ?? null);
  if (fromName) {
    log.push(`${fileName}: Property Code ${fromName.code} taken from ${fromName.how}.`);
    return fromName.code;
  }
  const hint = fileCount === 1 ? 'Enter it in the Property Code setting.' : 'Rename the file to start with the property code (e.g. "b09 ... report.xls").';
  const message = `Property Code missing for ${fileName}: it is not in the file name${ctx?.lookup ? '' : ' (and no Property Matrix was uploaded to look it up)'}. ${hint}`;
  issues.push({ sheet, column: 'Property_Code', row: 0, message, file: fileName });
  log.push(`${fileName}: skipped (Property Code missing).`);
  return null;
}
