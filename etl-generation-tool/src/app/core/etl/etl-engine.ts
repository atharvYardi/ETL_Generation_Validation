import { ErrorEntry, EtlModuleResult, InputFile, ModuleId, RunOptions, RunProgress, ScanEntry } from '../models/etl.models';
import { validateTable } from '../validation/table-validator';
import { propertyCodeOf } from './modules/sources-reasons.etl';
import { LayoutMapping, describeLayout, hasMappings, ruleSheets } from './layout-mapping';
import { PropertyLookup, buildingAddresses, propertyFromFileName } from './property-lookup';
import { SourceBook } from './source-book';
import { etlServiceFor } from './sources/etl-service.factory';

/** `Dir(folder & "*.xls*")`: Excel workbooks only, no temp (~$) files, alphabetical like NTFS. */
export function isWorkbookName(name: string): boolean {
  const base = name.split(/[\\/]/).pop() ?? name;
  return !base.startsWith('~$') && /\.xls[^.\\/]*$/i.test(base);
}

export function sortLikeDir(files: InputFile[]): InputFile[] {
  return [...files].sort((a, b) => a.name.localeCompare(b.name, undefined, { sensitivity: 'base' }));
}

/** The generators live in the ETL services (`sources/`); `options.source` selects the one that runs (default MRI BostonPost). */
export function isImplemented(id: ModuleId, options?: RunOptions): boolean {
  return etlServiceFor(options?.source).isImplemented(id, options);
}

// ------------------------------------------------------------------ parsing (the expensive part)

/**
 * Sheets each upload really needs. Reading only these keeps big Compliance Workbooks (20+ sheets) and big
 * matrices cheap: parsing dominates the run time. `first` = the first sheet only (`Sheets(1)`).
 * The compliance list is the union of every ported Compliance Workbook module so one parse serves all of them.
 */
type Wanted = 'first' | string[] | 'all';
/** `extraSheets`: more sheets of a Compliance Workbook (the Property ETL's program sheets, lower case). */
function wantedSheets(role: string | undefined, extraSheets: string[] = []): Wanted {
  switch (role) {
    case 'matrix':
    case 'resresidents':
    case 'rentroll':
    case 'deposit':
    case 'aging':
      return 'all';
    case 'active': // Sheets(1)
    case 'communit': // Sheets(1)
      return 'first';
    case 'compliance':
      return [
        'property control', 'sources', 'results & reasons', 'building info', 'ami & unit type mapping', 'unit type charges',
        ...extraSheets,
      ];
    case 'ssn':
      return ['pivot', 'baseline']; // Baseline!A1 holds the contract number (AffUnits)
    default:
      return 'all';
  }
}

/** Parsed workbooks stay in memory between runs (a batch run, or several modules on the same folder, parse a file once). */
const BOOK_CACHE = new Map<string, SourceBook>();
const CACHE_LIMIT = 24;

function parse(f: InputFile, extraSheets: string[] = []): SourceBook {
  const wanted = wantedSheets(f.role, extraSheets);
  const cacheKey = f.key ? `${f.key}|${Array.isArray(wanted) ? wanted.join(',') : wanted}` : null;
  if (cacheKey) {
    const hit = BOOK_CACHE.get(cacheKey);
    if (hit) {
      BOOK_CACHE.delete(cacheKey); // refresh LRU position
      BOOK_CACHE.set(cacheKey, hit);
      return hit;
    }
  }
  const book = SourceBook.fromBuffer(f.name, f.buffer, wanted);
  if (cacheKey) {
    BOOK_CACHE.set(cacheKey, book);
    while (BOOK_CACHE.size > CACHE_LIMIT) BOOK_CACHE.delete(BOOK_CACHE.keys().next().value as string);
  }
  return book;
}

/** The client layout of a run (Tools > Layout Mapping): null when none is set, so the standard rules apply. */
function layoutOf(layout: LayoutMapping | null | undefined): LayoutMapping | null {
  return layout && hasMappings(layout) ? layout : null;
}

/**
 * Property-wise grouping preview: which property each uploaded file belongs to.
 * Compliance Workbooks: Property Control!B3, else the Property Matrix lookup (name / building address).
 * Property Matrix: lists many properties. Reports (rent roll, deposits ...): the property code at the start of the file name
 * (e.g. "b09 country club apartments_community rent roll.xls") or the property name found in it.
 */
export function scanFiles(files: InputFile[], layoutMapping?: LayoutMapping | null): ScanEntry[] {
  const layout = layoutOf(layoutMapping);
  const eligible = sortLikeDir(files.filter((f) => isWorkbookName(f.name)));
  const matrixBooks: SourceBook[] = [];
  const parsed = new Map<InputFile, SourceBook>();
  for (const f of eligible) {
    if (f.role !== 'matrix' && f.role !== 'compliance') continue;
    try {
      const b = parse(f);
      b.role = f.role;
      parsed.set(f, b);
      if (f.role === 'matrix') matrixBooks.push(b);
    } catch {
      /* reported when the module runs */
    }
  }
  const lookup = matrixBooks.length > 0 ? new PropertyLookup(matrixBooks, layout) : null;

  return eligible.map((f): ScanEntry => {
    const role = f.role ?? '';
    const book = parsed.get(f);
    if (role === 'matrix') return { name: f.name, role, property: null, how: 'Property Matrix', properties: book ? new PropertyLookup([book], layout).size : 0 };
    if (role === 'compliance' && book) {
      const own = propertyCodeOf(book);
      if (own) return { name: f.name, role, property: own, how: 'Property Control!B3' };
      const found = lookup?.resolve(f.name, buildingAddresses(book));
      if (found) return { name: f.name, role, property: found.code, how: `Property Matrix (${found.how})` };
      return { name: f.name, role, property: null, how: 'Property Control!B3 is blank and no Property Matrix match' };
    }
    const hit = propertyFromFileName(f.name, lookup);
    if (hit) return { name: f.name, role, property: hit.code, how: hit.how };
    return { name: f.name, role, property: null, how: 'property not recognised from the file name' };
  });
}

/**
 * Runs one module over its uploaded workbooks. Pure (no DOM), so it runs inside the Web Worker and in unit tests.
 * Workbooks are parsed one at a time (progress per file) and validation runs once the sheet is built, the same
 * rules the workbook applies cell by cell via Worksheet_Change.
 */
export function runModule(id: ModuleId, files: InputFile[], onProgress?: (p: RunProgress) => void, options?: RunOptions): EtlModuleResult {
  const service = etlServiceFor(options?.source);
  const builder = service.builderFor(id, options);
  if (!builder) throw new Error(`Module "${id}" is not implemented yet for ${service.source}.`);

  // The client layout (Tools > Layout Mapping) names the sheets of a Compliance Workbook that the Property ETL must read.
  const layout = layoutOf(options?.layout);
  const extraSheets = id === 'property' ? ruleSheets(layout) : [];
  const eligible = sortLikeDir(files.filter((f) => isWorkbookName(f.name)));
  const total = eligible.length + 2; // + build + validate
  const books: SourceBook[] = [];
  const parseIssues: string[] = [];
  // One Compliance Workbook = one property: report "Processing Property i of n".
  const propertyFiles = eligible.filter((f) => f.role === 'compliance').length;
  let propertyNo = 0;
  eligible.forEach((f, i) => {
    const label = f.role === 'compliance' && propertyFiles > 0 ? `Processing Property ${++propertyNo} of ${propertyFiles}: ${f.name}` : `Reading ${f.name}`;
    onProgress?.({ done: i, total, message: label });
    try {
      const book = parse(f, extraSheets);
      book.role = f.role;
      books.push(book);
    } catch (e) {
      parseIssues.push(`${f.name}: could not be opened (${e instanceof Error ? e.message : e}).`);
    }
  });

  // Modules other than Property read the Property Matrix only to look up a blank Voyager Property Code.
  const isProperty = id === 'property';
  const matrixBooks = isProperty ? [] : books.filter((b) => b.role === 'matrix');
  // Property: Compliance Workbooks (when provided) only decide WHICH matrix properties are generated; they are not parsed as sources.
  const scopeBooks = isProperty ? books.filter((b) => b.role === 'compliance') : [];
  const mainBooks = isProperty ? books.filter((b) => b.role !== 'compliance') : books.filter((b) => b.role !== 'matrix');
  const lookup = matrixBooks.length > 0 ? new PropertyLookup(matrixBooks, layout) : null;

  let scope: Map<string, string> | null = null;
  let compliance: Map<string, SourceBook> | null = null;
  const scopeIssues: ErrorEntry[] = [];
  if (isProperty && scopeBooks.length > 0) {
    scope = new Map();
    compliance = new Map();
    const byMatrix = new PropertyLookup(mainBooks, layout);
    for (const wb of scopeBooks) {
      const code = propertyCodeOf(wb) ?? byMatrix.resolve(wb.name, buildingAddresses(wb))?.code ?? null;
      if (code) {
        scope.set(code.toLowerCase(), wb.name);
        compliance.set(code.toLowerCase(), wb);
      } else {
        scopeIssues.push({
          sheet: 'ETL_CommProp',
          column: 'Property_Code',
          row: 0,
          file: wb.name,
          message: `Could not tell which Property Matrix property belongs to ${wb.name} (Property Control!B3 is blank and no matrix property matches its name or building address). Nothing was generated for it.`,
        });
      }
    }
  }

  onProgress?.({ done: eligible.length, total, message: 'Applying macro rules' });
  const result = builder(mainBooks, { lookup: lookup && lookup.size > 0 ? lookup : null, scope, compliance, layout, options });
  result.issues.push(...scopeIssues);
  result.log.unshift(...(layout ? [`Client layout applied (Tools > Layout Mapping): ${describeLayout(layout)}.`] : []), ...parseIssues);

  onProgress?.({ done: eligible.length + 1, total, message: 'Validating output' });
  for (const t of result.tables) result.issues.push(...validateTable(t));

  onProgress?.({ done: total, total, message: 'Done' });
  return result;
}
