import type { LayoutMapping } from '../etl/layout-mapping';
import type { EtlSource } from '../etl/sources/etl-source';

/**
 * Cell value as written to an ETL sheet. `null` = empty cell.
 * `Date` = a real Excel date (wall-clock stored in UTC fields, midnight unless a time was present).
 */
export type CellValue = string | number | boolean | Date | null;

/** One generated ETL sheet: row 1 = title, row 2 = headers, rows 3.. = data (same layout as the workbook). */
export interface EtlTable {
  sheet: string;
  title: string;
  headers: string[];
  rows: CellValue[][];
  /**
   * Property code each row belongs to, for sheets that have no Property_Code column (e.g. ResUnitTypeDetails).
   * Parallel to `rows`; omitted when the sheet has a Property_Code column.
   */
  owners?: string[];
  /**
   * Excel number format per header, for sheets whose layout differs from the default template (RealPage).
   * Omitted = the format of the template sheet (MRI BostonPost).
   */
  formats?: Record<string, string>;
}

/** Equivalent of one row on the workbook's Error_Tracking sheet (Sheet, Column, Row, Error Logs). */
export interface ErrorEntry {
  sheet: string;
  column: string;
  /** Worksheet row in the ETL sheet (data starts at row 3). 0 = file-level issue (no row). */
  row: number;
  message: string;
  /** Source file the issue came from, when known. */
  file?: string;
}

export interface EtlModuleResult {
  tables: EtlTable[];
  issues: ErrorEntry[];
  /** Per-file notes (what the macro shows in MsgBoxes), shown in the run log. */
  log: string[];
}

export interface InputFile {
  name: string;
  buffer: ArrayBuffer;
  /** Input id the file was uploaded for (modules with several sources). */
  role?: string;
  /** name|size|lastModified: lets the worker reuse an already parsed workbook. */
  key?: string;
}

/** Run options that change which macro a module runs. */
/** One COA Mapping row as the ETL builders need it. */
export interface CoaLite {
  /** Source Charge Code (the macro's "Source Charge Code Name"). */
  source: string;
  /** Voyager Charge Code. */
  voyager: string;
  /** Charge Description (the macro's "Voyager Charge Code Name"). */
  description: string;
  /** "Is Subsidy Charge Code": Yes / No / blank. */
  subsidy?: string;
  /** "Is Suspense Charge Code": Yes (prepayment to suspense) / No (prepayment) / blank (charge). */
  suspense?: string;
}

export interface RunOptions {
  /** ETL Source selected in the header; missing = MRI BostonPost. Decides which ETL service generates the module. */
  source?: EtlSource;
  /** Resident: "This is a 50059 property" (Resident50059.bas instead of Resident.bas). */
  is50059?: boolean;
  /** Values of the module's own settings (`ModuleDef.options`), by option id. */
  values?: Record<string, string>;
  /** ETL objects ticked inside the module (Unit: `communits`, `affunits`). */
  objects?: Record<string, boolean>;
  /** COA Mapping page rows (Security Deposit, Lease Charges and Charges & Prepayments read it). */
  coa?: CoaLite[];
  /** Source-to-Voyager Mapping page rows by mapping set id ('resident-columns', 'resident-keys' ...). Missing = the workbook defaults. */
  mappings?: Record<string, { source: string; target: string; flags?: Record<string, string> }[]>;
  /** Tools > Layout Mapping: the client's matrix headers and program rules. Missing / empty = the standard rules. */
  layout?: LayoutMapping;
}

/** A setting a module asks for besides its files (the macro reads these from the module's sheet: Property Code, Go Live Date ...). */
export interface ModuleOptionDef {
  id: string;
  label: string;
  hint: string;
  type: 'date' | 'text';
  required: boolean;
  placeholder?: string;
  /** Value of the setting until the user types one (the workbook's own cell value). */
  defaultValue?: string;
  /** Conditional setting; every listed condition must hold (same meaning as `ModuleInputDef.when`). */
  when?: ('50059' | 'affunits' | 'standard')[];
}

export type RunProgress = { done: number; total: number; message: string };

/** Which property an uploaded file belongs to, found before generation (property-wise grouping preview). */
export interface ScanEntry {
  name: string;
  /** Input id the file was uploaded for. */
  role: string;
  /** Property code, or null when it cannot be told. */
  property: string | null;
  /** How the property was found, for the preview. */
  how: string;
  /** Property Matrix files: how many properties the file lists. */
  properties?: number;
}

export type ModuleId =
  | 'property'
  | 'property-sources'
  | 'building'
  | 'unit-type'
  | 'unit-type-charges'
  | 'unit'
  | 'results-reasons'
  | 'resident'
  | 'roommate'
  | 'lease-charges'
  | 'security-deposit'
  | 'charges-prepayments';

export type ModuleStatus = 'ready' | 'planned';

export interface ModuleInputDef {
  id: string;
  label: string;
  hint: string;
  required: boolean;
  /** true = a folder of workbooks (macro reads every *.xls* in the folder). */
  folder: boolean;
  /**
   * Conditional section; every listed condition must hold. `50059`: the property is a 50059 property.
   * `affunits`: the AffUnits ETL is selected. `standard`: the property is NOT a 50059 property.
   */
  when?: ('50059' | 'affunits' | 'standard')[];
  /**
   * Main_Filter folder this input comes from. Shared inputs are uploaded once on the Dashboard and are
   * never requested again inside a module.
   */
  shared?: SharedSource;
}

/** Main_Filter folders: Property Matrix folder (C8) and Compliance Workbook folder (C13). */
export type SharedSource = 'matrix' | 'compliance';

/** One selectable ETL object inside a module (e.g. CommUnits / AffUnits in Unit). */
export interface ModuleObjectDef {
  id: string;
  label: string;
  /** ETL sheet it produces. */
  sheet: string;
}

export interface ModuleDef {
  id: ModuleId;
  letter: string;
  title: string;
  /** Workbook source sheet(s)/areas this module reads. */
  macroSource: string;
  /** ETL sheet(s) it produces. */
  outputs: string[];
  /** Download file base name(s), e.g. ETL_All_CommProp. */
  outputFiles: string[];
  inputs: ModuleInputDef[];
  /** Settings asked for besides files (Property Code, Go Live Date ...). */
  options?: ModuleOptionDef[];
  /** Optional ETL objects of the module the user can switch on/off. */
  objects?: ModuleObjectDef[];
  status: ModuleStatus;
  /** The macro is ported for 50059 mode even though the standard flow is not. */
  ready50059?: boolean;
  /** Main_Filter checkbox cell that selects this ETL (AB2..AB8), if any. */
  mainFilterCell?: string;
  summary: string;
}
