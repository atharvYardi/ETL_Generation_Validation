import { ErrorEntry, EtlModuleResult } from '../../models/etl.models';
import { EtlSheetBuilder } from '../etl-template';
import { BuildContext, buildingAddresses } from '../property-lookup';
import { SourceBook } from '../source-book';
import { cleanTrim, cstr, vbaTrim } from '../vba-helpers';

/**
 * Sources_Reasons.Populate_ETL_Templates_SR - Compliance Workbook folder (Main_Filter!C13).
 *   Populate_ETL_ResSourceNames   -> ETL_ResSourceNames
 *   Populate_ETL_ResCancelReasons -> ETL_ResCancelReasons (sheet "ETL_Rescancelreasons")
 * Both functions swallow every failure (`GoTo CleanFail`) and simply skip the workbook, so skipped
 * files are reported in the run log only (the macro shows nothing for them).
 */

export function propertyCodeOf(book: SourceBook): string | null {
  const pc = book.sheet('Property Control');
  if (!pc) return null;
  if (pc.isError(3, 2)) return null; // Trim(error) -> run-time error -> CleanFail
  const code = vbaTrim(cstr(pc.value(3, 2)));
  return code === '' ? null : code;
}

/**
 * Property Control!B3, or (tool addition) the code looked up in the Property Matrix when B3 is blank.
 * Returns null when neither exists; the workbook is then skipped, as the macro does, but the reason is reported.
 */
export function propertyCodeFor(book: SourceBook, ctx: BuildContext | undefined, sheet: string, log: string[], issues: ErrorEntry[]): string | null {
  const own = propertyCodeOf(book);
  if (own !== null) return own;
  const found = ctx?.lookup?.resolve(book.name, buildingAddresses(book));
  if (found) {
    log.push(`${book.name}: Property Control!B3 is blank; Voyager Property Code ${found.code} taken from the Property Matrix (matched by ${found.how}).`);
    return found.code;
  }
  const why = ctx?.lookup
    ? 'no matching property was found in the Property Matrix'
    : 'upload the Property Matrix on the Dashboard to look it up by property name';
  const message = `Property Control!B3 (Voyager Property Code) is blank in ${book.name} and ${why}. The workbook was skipped.`;
  log.push(`${book.name}: skipped (${message})`);
  issues.push({ sheet, column: 'Property_Code', row: 0, message, file: book.name });
  return null;
}

/**
 * Tool addition for sheets whose own "Property Code" column is a formula on Property Control!B3 (reads 0 while B3 is blank):
 * the Property Matrix code to use instead, or null (an issue is reported) when it cannot be found. Returns null without
 * an issue when B3 itself holds the code, because the sheet's own values are then right.
 */
export function propertyCodeFallback(book: SourceBook, ctx: BuildContext | undefined, sheet: string, log: string[], issues: ErrorEntry[]): string | null {
  if (propertyCodeOf(book) !== null) return null;
  const found = ctx?.lookup?.resolve(book.name, buildingAddresses(book));
  if (found) {
    log.push(`${book.name}: Property Control!B3 is blank; Property_Code ${found.code} taken from the Property Matrix (matched by ${found.how}).`);
    return found.code;
  }
  const why = ctx?.lookup ? 'no matching property was found in the Property Matrix' : 'upload the Property Matrix on the Dashboard to look it up by property name';
  const message = `Property_Code is 0/blank for ${book.name}: Property Control!B3 (Voyager Property Code) is blank and ${why}.`;
  issues.push({ sheet, column: 'Property_Code', row: 0, message, file: book.name });
  log.push(`${book.name}: ${message}`);
  return null;
}

export function buildSourceNames(books: SourceBook[], ctx?: BuildContext): EtlModuleResult {
  const out = new EtlSheetBuilder('ETL_ResSourceNames');
  const log: string[] = [];
  const issues: ErrorEntry[] = [];
  let any = false;

  for (const book of books) {
    const code = propertyCodeFor(book, ctx, 'ETL_ResSourceNames', log, issues);
    if (code === null) continue;
    const g = book.sheet('Sources');
    if (!g) {
      log.push(`${book.name}: skipped (sheet "Sources" not found).`);
      continue;
    }
    const lastRow = g.lastRowInColumn(1);
    if (lastRow < 2) {
      log.push(`${book.name}: skipped (no source rows).`);
      continue;
    }
    let added = 0;
    for (let r = 2; r <= lastRow; r++) {
      if (g.isError(r, 1)) {
        // CleanTrim(#error) -> run-time error -> CleanFail; rows already written stay.
        log.push(`${book.name}: stopped at row ${r} (error value in Sources!A${r}).`);
        break;
      }
      const name = cleanTrim(cstr(g.value(r, 1)));
      if (name === '') continue;
      out.startRow();
      out.setString('Property_Code', code);
      out.setString('Source_Name', name);
      added++;
    }
    any = true;
    log.push(`${book.name}: ${added} source name(s) for ${code}.`);
  }
  if (!any && books.length > 0) log.push('No workbook produced Source Names.');
  return { tables: [out.build()], issues, log };
}

export const CANCEL_REASON_REQUIRED_HEADERS = ['Description', 'Contact Results', 'Unqualified Results', 'Cancel Application', 'Denials', 'Cancel MI'];

export function buildCancelReasons(books: SourceBook[], ctx?: BuildContext): EtlModuleResult {
  const out = new EtlSheetBuilder('ETL_Rescancelreasons');
  const log: string[] = [];
  const issues: ErrorEntry[] = [];

  for (const book of books) {
    const code = propertyCodeFor(book, ctx, 'ETL_Rescancelreasons', log, issues);
    if (code === null) continue;
    const g = book.sheet('Results & Reasons');
    if (!g) {
      log.push(`${book.name}: skipped (sheet "Results & Reasons" not found).`);
      continue;
    }
    const lastRow = g.lastRowInColumn(1);
    const lastCol = g.lastColInRow(2);

    // headerMap: Trim(row 2 text) -> column; case-sensitive, last duplicate wins.
    const headerMap = new Map<string, number>();
    let headerError = false;
    for (let c = 1; c <= lastCol; c++) {
      if (g.isError(2, c)) {
        headerError = true;
        break;
      }
      headerMap.set(vbaTrim(cstr(g.value(2, c))), c);
    }
    if (headerError) {
      log.push(`${book.name}: skipped (error value in header row).`);
      continue;
    }
    const missing = CANCEL_REASON_REQUIRED_HEADERS.find((h) => !headerMap.has(h));
    if (missing) {
      log.push(`${book.name}: skipped (required header "${missing}" not found on row 2).`);
      continue;
    }

    const flagCols: [string, string][] = [
      ['Contact Results', 'Contact_Results'],
      ['Unqualified Results', 'Unqualified_Results'],
      ['Cancel Application', 'Cancel_Application'],
      ['Denials', 'Denials'],
      ['Cancel MI', 'Cancel_Move_In'],
    ];
    const descCol = headerMap.get('Description')!;
    let added = 0;
    try {
      for (let r = 3; r <= lastRow; r++) {
        if (g.isError(r, descCol)) throw new Error(`error value in row ${r}`);
        const reason = vbaTrim(cstr(g.value(r, descCol)));
        if (reason === '') continue;
        out.startRow();
        out.setString('Property_Code', code);
        out.setString('Reasons', reason);
        for (const [src, target] of flagCols) {
          const c = headerMap.get(src)!;
          if (g.isError(r, c)) throw new Error(`error value in row ${r}`);
          if (cleanTrim(cstr(g.value(r, c))) !== '') out.setRaw(target, -1);
        }
        added++;
      }
    } catch (e) {
      log.push(`${book.name}: stopped (${e instanceof Error ? e.message : e}); rows already written are kept.`);
    }
    log.push(`${book.name}: ${added} reason(s) for ${code}.`);
  }
  return { tables: [out.build()], issues, log };
}
