import { ErrorEntry, EtlModuleResult } from '../../models/etl.models';
import { EtlSheetBuilder } from '../etl-template';
import { MatrixField, PROJECT_TYPES, complianceRules, findHeaderCell, firstHeader, programTypesOf } from '../layout-mapping';
import { BuildContext } from '../property-lookup';
import { SheetGrid } from '../sheet-grid';
import { SourceBook } from '../source-book';
import { cstr, findHeaderColumnSmartExact, findHeaderRowSmart, vbaTrim } from '../vba-helpers';

/** Property.Populate_ETL_CommProp - Property Matrix folder (Main_Filter!C8) -> ETL_CommProp. */

export const US_STATES: Record<string, string> = {
  Alabama: 'AL', Alaska: 'AK', Arizona: 'AZ', Arkansas: 'AR', California: 'CA', Colorado: 'CO', Connecticut: 'CT',
  Delaware: 'DE', Florida: 'FL', Georgia: 'GA', Hawaii: 'HI', Idaho: 'ID', Illinois: 'IL', Indiana: 'IN', Iowa: 'IA',
  Kansas: 'KS', Kentucky: 'KY', Louisiana: 'LA', Maine: 'ME', Maryland: 'MD', Massachusetts: 'MA', Michigan: 'MI',
  Minnesota: 'MN', Mississippi: 'MS', Missouri: 'MO', Montana: 'MT', Nebraska: 'NE', Nevada: 'NV',
  'New Hampshire': 'NH', 'New Jersey': 'NJ', 'New Mexico': 'NM', 'New York': 'NY', 'North Carolina': 'NC',
  'North Dakota': 'ND', Ohio: 'OH', Oklahoma: 'OK', Oregon: 'OR', Pennsylvania: 'PA', 'Rhode Island': 'RI',
  'South Carolina': 'SC', 'South Dakota': 'SD', Tennessee: 'TN', Texas: 'TX', Utah: 'UT', Vermont: 'VT',
  Virginia: 'VA', Washington: 'WA', 'West Virginia': 'WV', Wisconsin: 'WI', Wyoming: 'WY',
  'District of Columbia': 'DC', Guam: 'GU', 'Marshall Islands': 'MH', 'Northern Mariana Island': 'MP',
  'Puerto Rico': 'PR', 'Virgin Islands': 'VI', 'Armed Forces Americas': 'AA', 'Armed Forces Pacific': 'AP',
};

export const AFFORDABLE_HEADERS = [
  'Project-Based Section 8 HUD/50059',
  'Section 202 HUD/50059',
  'Section 202 HUD/500592',
  'Section 236',
  'RAD PBV',
  'RAD PBRA',
  'RAD In Phase-In',
  'RAD - Actively Converting',
  'RAD - Reporting Agency',
  'Low Income Housing Tax Credit',
  'Tenant-Based Section 8 Vouchers',
  'HOME',
  'Rural Development',
  'Rent Stabilized',
  'SCRIE',
  'DRIE',
  'Bond',
  'Local Program (List all local programs.)',
  'Local Programs - Reporting Requirements',
];

const PROJ_A_HEADERS = ['Project-Based Section 8 HUD/50059', 'Section 202 HUD/50059', 'Section 202 HUD/500592'];

const SHEET = 'ETL_CommProp';

/** `Trim(cell.Value)`; an Excel error cell raises "Type mismatch" in VBA, which aborts the macro. */
function trimCell(g: SheetGrid, r: number, c: number): string {
  if (g.isError(r, c)) throw new Error(`Type mismatch (error value) at row ${r}, column ${c}`);
  return vbaTrim(cstr(g.value(r, c)));
}

/** Last column on rows 1-20 whose header text (spaces/slashes removed, upper-case) equals `name`. */
function lastColumnNamed(g: SheetGrid, name: string): number {
  const norm = (s: string) => s.replace(/[ /\r\n]/g, '').toUpperCase();
  const target = norm(name);
  let found = 0;
  for (let r = 1; r <= 20; r++) {
    const lastCol = g.lastColInRow(r);
    for (let c = 1; c <= lastCol; c++) if (norm(g.text(r, c)) === target) found = Math.max(found, c);
  }
  return found;
}

export function buildCommProp(books: SourceBook[], ctx?: BuildContext): EtlModuleResult {
  const scope = ctx?.scope ?? null;
  const written = new Set<string>();
  const out = new EtlSheetBuilder(SHEET);
  const issues: ErrorEntry[] = [];
  const log: string[] = [];
  const fileIssue = (file: string, column: string, message: string) => {
    issues.push({ sheet: SHEET, column, row: 0, message, file });
    log.push(`${file}: ${message}`);
  };

  if (books.length === 0) {
    log.push('No Excel files found in the Property Matrix folder.');
    return { tables: [out.build()], issues, log };
  }

  for (const book of books) {
    const g = book.firstSheet();
    if (!g) continue;

    // ---- smart header map ----
    const sMap: [string, number][] = [];
    sMap.push(['Property_Code', findHeaderColumnSmartExact(g, 'Property Code')]);
    let addr1 = findHeaderColumnSmartExact(g, 'Property Name/Description');
    if (addr1 === 0) addr1 = findHeaderColumnSmartExact(g, 'Property Name');
    sMap.push(['Addr1', addr1]);
    sMap.push(['Addr2', findHeaderColumnSmartExact(g, 'Property Address 1')]);
    sMap.push(['City', findHeaderColumnSmartExact(g, 'Property City')]);
    sMap.push(['State', findHeaderColumnSmartExact(g, 'Property State')]);
    sMap.push(['ZipCode', findHeaderColumnSmartExact(g, 'Property ZIP')]);

    // TOOL ADDITION: the CONAM "Property List with Phases" layout (Property_Code, Street Address, City, State, Zip and
    // unit-count program columns). Used only when the standard "Property Code" header is absent.
    // TOOL ADDITION: the client's Layout Mapping Sheet. When its Property Code header is in this file, the sheet's headers are used.
    const lay = ctx?.layout ?? null;
    const mappedCode = lay ? firstHeader(g, lay.matrix.code) : null;

    const alt = !mappedCode && sMap[0][1] === 0 && findHeaderColumnSmartExact(g, 'Property_Code') > 0;
    if (alt) {
      const aliases: Record<string, string> = { Property_Code: 'Property_Code', Addr2: 'Street Address', City: 'City', State: 'State', ZipCode: 'Zip' };
      for (const entry of sMap) if (entry[1] === 0 && aliases[entry[0]]) entry[1] = findHeaderColumnSmartExact(g, aliases[entry[0]]);
      log.push(`${book.name}: CONAM matrix layout detected (Property_Code / Street Address / City / State / Zip).`);
    }

    // TOOL ADDITION: the "Property Shell Info" layout (Yardi ID, Property Name, Street Address, City, State, Zip, Units). It has no
    // affordable-program columns, so Affordable / Project_Type come from the Compliance Workbooks (see programTypesOf).
    const shell = !mappedCode && !alt && sMap[0][1] === 0 && findHeaderColumnSmartExact(g, 'Yardi ID') > 0;
    // `custom` = a layout without the macro's affordable-program columns: the Layout Mapping Sheet or "Property Shell Info".
    const custom = mappedCode !== null || shell;
    let customHeaderRow = 0;
    const customPrograms: { col: number; type: string }[] = [];
    if (custom) {
      const builtin: Record<string, string[]> = { Property_Code: ['Yardi ID'], Addr1: [], Addr2: ['Street Address'], City: ['City'], State: ['State'], ZipCode: ['Zip'] };
      const fieldOf: Record<string, MatrixField> = { Property_Code: 'code', Addr1: 'name', Addr2: 'address', City: 'city', State: 'state', ZipCode: 'zip' };
      for (const entry of sMap) {
        const fromSheet = lay ? firstHeader(g, lay.matrix[fieldOf[entry[0]]]) : null;
        entry[1] = fromSheet?.col ?? (entry[1] > 0 ? entry[1] : (firstHeader(g, builtin[entry[0]])?.col ?? 0));
      }
      customHeaderRow = (mappedCode ?? firstHeader(g, ['Yardi ID']))?.row ?? 0;
      log.push(
        mappedCode
          ? `${book.name}: columns taken from the Layout Mapping Sheet (Property Code = "${mappedCode.name}").`
          : `${book.name}: Property Shell Info matrix layout detected (Yardi ID / Property Name / Street Address / City / State / Zip).`,
      );
      for (const p of lay?.matrixPrograms ?? []) {
        const hit = findHeaderCell(g, p.header);
        if (hit) customPrograms.push({ col: hit.col, type: p.projectType });
        else log.push(`${book.name}: Matrix Programs header "${p.header}" was not found.`);
      }
      if (customPrograms.length > 0) log.push(`${book.name}: Affordable / Project_Type come from ${customPrograms.length} program column(s) of the matrix.`);
      else if ((!ctx?.compliance || ctx.compliance.size === 0) && !AFFORDABLE_HEADERS.some((h) => findHeaderColumnSmartExact(g, h) > 0)) {
        log.push(`${book.name}: no program columns and no Compliance Workbooks were provided, so Affordable and Project_Type cannot be worked out for this layout; Affordable is 0.`);
      }
    }
    const col = new Map(sMap);

    // Standard layout: any non-blank cell marks the program (the macro). CONAM layout holds unit counts, so 0 = none.
    const isSet = (r: number, c: number): boolean => {
      const v = trimCell(g, r, c);
      return alt ? v !== '' && !(/^[+-]?(\d+(\.\d*)?|\.\d+)$/.test(v) && Number(v) === 0) : v !== '';
    };

    // ---- affordable program columns ----
    const affordableCols: number[] = [];
    for (const h of AFFORDABLE_HEADERS) {
      const c = findHeaderColumnSmartExact(g, h);
      if (c > 0) affordableCols.push(c);
    }
    if (alt) {
      // LIHTC, HOME, HUD (unit-count section), RD and Other/Local Programs are the program columns of this layout.
      for (const h of ['LIHTC', 'RD', 'Other/ Local Programs']) {
        const c = findHeaderColumnSmartExact(g, h);
        if (c > 0 && !affordableCols.includes(c)) affordableCols.push(c);
      }
      const hud = lastColumnNamed(g, 'HUD');
      if (hud > 0 && !affordableCols.includes(hud)) affordableCols.push(hud);
    }
    if (!custom && affordableCols.length === 0) {
      fileIssue(book.name, 'Affordable programs', `Affordable program headers missing in: ${book.name}`);
      continue;
    }

    // ---- project type columns ----
    const projA: number[] = [];
    for (const h of PROJ_A_HEADERS) {
      const c = findHeaderColumnSmartExact(g, h);
      if (c > 0) projA.push(c);
    }
    let projB = findHeaderColumnSmartExact(g, 'Low Income Housing Tax Credit');
    const projD = findHeaderColumnSmartExact(g, 'HOME');
    let projE = findHeaderColumnSmartExact(g, 'Rural Development');
    if (alt) {
      if (projB === 0) projB = findHeaderColumnSmartExact(g, 'LIHTC');
      if (projE === 0) projE = findHeaderColumnSmartExact(g, 'RD');
      const hud = lastColumnNamed(g, 'HUD');
      if (hud > 0 && projA.length === 0) projA.push(hud);
    }

    // ---- required basic fields ----
    const missing = sMap.find(([, c]) => c === 0);
    if (missing) {
      // The macro reports only the first missing column by its internal name. The headers it searches for are added here.
      const searched: Record<string, string> = {
        Property_Code: 'Property Code',
        Addr1: 'Property Name/Description or Property Name',
        Addr2: 'Property Address 1',
        City: 'Property City',
        State: 'Property State',
        ZipCode: 'Property ZIP',
      };
      const allMissing = sMap.filter(([, c]) => c === 0).map(([k]) => `"${searched[k] ?? k}"`).join(', ');
      fileIssue(
        book.name,
        missing[0],
        `Source column '${missing[0]}' not found in: ${book.name}. Headers missing from the first sheet: ${allMissing}.`,
      );
      continue;
    }

    const headerRow =
      findHeaderRowSmart(g, 'Property Code') || (alt ? findHeaderRowSmart(g, 'Property_Code') : 0) || customHeaderRow;
    if (headerRow === 0) {
      fileIssue(book.name, 'Property Code', `Header row not found in: ${book.name}`);
      continue;
    }

    const lastRow = g.lastRowInColumn(col.get('Property_Code')!);
    try {
      for (let r = headerRow + 1; r <= lastRow; r++) {
        const propCode = trimCell(g, r, col.get('Property_Code')!);
        if (propCode === '') continue;
        if (scope) {
          const k = propCode.toLowerCase();
          if (!scope.has(k)) continue; // not one of the Compliance Workbooks provided
          written.add(k);
        }

        let affordable = false;
        for (const c of affordableCols) {
          if (isSet(r, c)) {
            affordable = true;
            break;
          }
        }

        let projectTypes = '';
        for (const c of projA) {
          if (isSet(r, c)) {
            projectTypes += 'A,';
            break;
          }
        }
        if (projB > 0 && isSet(r, projB)) projectTypes += 'B,';
        if (projD > 0 && isSet(r, projD)) projectTypes += 'D,';
        if (projE > 0 && isSet(r, projE)) projectTypes += 'E,';
        if (projectTypes.endsWith(',')) projectTypes = projectTypes.slice(0, -1);

        if (custom && customPrograms.length > 0) {
          const types = new Set<string>();
          affordable = false;
          for (const p of customPrograms) {
            if (!isSet(r, p.col)) continue;
            affordable = true;
            if (p.type) types.add(p.type);
          }
          projectTypes = PROJECT_TYPES.filter((t) => types.has(t)).join(',');
        } else if (custom && affordableCols.length === 0) {
          // no program columns in the matrix: the Compliance Workbook decides
          const wb = ctx?.compliance?.get(propCode.toLowerCase());
          if (wb) {
            projectTypes = programTypesOf(wb, complianceRules(lay));
            affordable = true; // a property with a Compliance Workbook is an affordable property
            log.push(`${propCode}: Affordable = 1, Project_Type "${projectTypes}" from ${wb.name} (program sheets with data).`);
          }
        }

        let state = trimCell(g, r, col.get('State')!);
        if (state.length > 2 && Object.prototype.hasOwnProperty.call(US_STATES, state)) state = US_STATES[state];
        state = state.toUpperCase();

        out.startRow();
        out.setString('Property_Code', propCode);
        out.setString('Country', 'US');
        out.setString('Addr1', trimCell(g, r, col.get('Addr1')!));
        out.setString('Addr2', trimCell(g, r, col.get('Addr2')!));
        out.setString('City', trimCell(g, r, col.get('City')!));
        out.setString('State', state);
        out.setString('ZipCode', trimCell(g, r, col.get('ZipCode')!), true); // "'" & Trim(...) forces text
        out.setRaw('Residential', 1);
        out.setRaw('Affordable', affordable ? 1 : 0);
        out.setString('Project_Type', projectTypes);
      }
    } catch (e) {
      // VBA ErrHandler: MsgBox "Error: ..." then Resume ExitHandler (whole macro stops, rows so far stay).
      const msg = e instanceof Error ? e.message : String(e);
      fileIssue(book.name, '(file)', `Error: ${msg}. Generation stopped.`);
      break;
    }
  }

  if (scope) {
    log.push(`Limited to the ${scope.size} propert${scope.size === 1 ? 'y' : 'ies'} of the Compliance Workbooks provided; other Property Matrix rows were not generated.`);
    for (const [code, workbook] of scope) {
      if (!written.has(code)) fileIssue(workbook, 'Property_Code', `Property code "${code}" (from ${workbook}) was not found in the Property Matrix.`);
    }
  }

  return { tables: [out.build()], issues, log };
}
