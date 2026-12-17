import { SourceBook } from '../source-book';
import { vbaTrim } from '../vba-helpers';

const AMI_SHEET = 'AMI & Unit Type Mapping';
const MACRO_HEADER = 'Market Unit Rent';
export const DEFAULT_RENT_HEADER = 'Basic Unit Rent';

const norm = (s: string): string => s.replace(/[\r\n]+/g, '').trim().toLowerCase();

/**
 * Some Compliance Workbooks (e.g. the AWI management client's "Property & Compliance" workbook) have no "Market Unit Rent"
 * column on "AMI & Unit Type Mapping": they carry "Basic Unit Rent" / "Note Rent" instead, and the macros stop with
 * "column not found". When that column is missing, the column named in the settings is read as the Market Unit Rent. A workbook that
 * has "Market Unit Rent" is never touched, so those run exactly like the macro.
 */
export function withMarketRentColumn(books: SourceBook[], rentHeader: string | undefined, log: string[]): SourceBook[] {
  const alias = vbaTrim(rentHeader ?? DEFAULT_RENT_HEADER);
  if (alias === '' || norm(alias) === norm(MACRO_HEADER)) return books;
  return books.map((b) => {
    if (b.role === 'rentroll' || b.role === 'ssn') return b;
    const ami = b.sheet(AMI_SHEET);
    if (!ami) return b;
    for (let c = 1; c <= ami.maxCol; c++) if (norm(ami.text(1, c)).includes(norm(MACRO_HEADER))) return b; // the macro's column exists
    const copy = b.withHeaderAlias(AMI_SHEET, alias, MACRO_HEADER);
    if (copy) log.push(`${b.name}: "${MACRO_HEADER}" not found on "${AMI_SHEET}"; the "${alias}" column is used as the Market Unit Rent.`);
    return copy ?? b;
  });
}
