/** Content of the Help window (header "?" button): sections of the left tree, their articles and the release notes. */

import {
  APP_RELEASE_DATE,
  APP_RELEASE_VERSION,
  VALIDATION_RELEASE_DATE,
  VALIDATION_RELEASE_VERSION,
} from './app-version';

export type HelpBlock =
  | { kind: 'p'; text: string }
  | { kind: 'steps'; heading?: string; items: { title: string; text: string }[] }
  | { kind: 'list'; items: string[] }
  | { kind: 'note'; text: string };

export interface HelpArticle {
  id: string;
  title: string;
  /** Name of the section it belongs to (shown in grey under the title). */
  section: string;
  blocks: HelpBlock[];
}

export interface HelpSection {
  id: string;
  label: string;
  articles: string[];
}

export interface ReleaseNote {
  version: string;
  date: string;
  items: string[];
}

export const HELP_ARTICLES: HelpArticle[] = [
  // —— Getting Started ——
  {
    id: 'how-to-use',
    title: 'How to Use This Tool',
    section: 'Getting Started',
    blocks: [
      {
        kind: 'p',
        text: 'This application has two parts. Use the Tool menu in the blue header to switch between them. Each part can use a different ETL source workbook: MRI BostonPost (the original Aff Implementation Tool) or RealPage.',
      },
      {
        kind: 'steps',
        heading: 'ETL Generation',
        items: [
          { title: 'Open the Dashboard', text: 'Choose Tool → ETL Generation → your source (MRI BostonPost or RealPage). The left menu shows Dashboard and each ETL module.' },
          { title: 'Upload source files', text: 'On the Dashboard, add the Property Matrix folder, Compliance Workbook folder, and any shared uploads. Properties are detected from your files.' },
          { title: 'Select ETLs and Generate', text: 'Tick the modules you need, then press Generate ETLs. Open each module from the sidebar to review grids, validation messages, and the run log.' },
          { title: 'Download', text: 'Use Download ZIP on the Dashboard, or download one property’s ETLs from a module’s Result area.' },
        ],
      },
      {
        kind: 'steps',
        heading: 'ETL Validation',
        items: [
          { title: 'Switch tool', text: 'Choose Tool → ETL Validation → the same source family you use in production.' },
          { title: 'Data setup', text: 'Load the Compliance Workbook (Property Matrix is optional). Press Next when properties appear.' },
          { title: 'Upload and validate', text: 'Open each module, choose a property, upload the Voyager/source reports it asks for, then press Validate.' },
          { title: 'Results', text: 'Open the Results tab to compare Source vs Voyager in the grid and export workbooks.' },
        ],
      },
      { kind: 'note', text: 'Files stay in your browser. Nothing is uploaded to a server.' },
    ],
  },
  {
    id: 'first-time-checklist',
    title: 'First-Time Checklist',
    section: 'Getting Started',
    blocks: [
      {
        kind: 'steps',
        items: [
          { title: 'Pick the correct Tool and ETL source', text: 'Tool → ETL Generation → MRI BostonPost or RealPage. The rules and some report headers differ between sources.' },
          { title: 'Gather folders', text: 'Property Matrix folder (all matrix .xls/.xlsx in one folder). Compliance Workbook folder (one workbook per property). Per-module reports (rent roll, aging, deposits) named with the property code, e.g. b09.' },
          { title: 'Set mappings once', text: 'COA Mapping, Source to Voyager Mapping, and Layout Mapping (only if your column names differ). These are shared across runs.' },
          { title: 'Run Property first', text: 'Many modules need Property_Code from the Property ETL or Compliance Workbook Property Control sheet.' },
          { title: 'Generate, fix, repeat', text: 'Yellow sidebar dots mean validation warnings. Red means failure or blocking errors. Read Validation and Error Tracking, fix sources or mappings, then Generate again.' },
        ],
      },
    ],
  },
  {
    id: 'browser',
    title: 'Browser Requirements',
    section: 'Getting Started',
    blocks: [
      { kind: 'p', text: 'Use a current version of Microsoft Edge or Google Chrome.' },
      {
        kind: 'list',
        items: [
          'All processing runs locally in the browser; your files are not sent to a server.',
          'Allow downloads from this site so ZIP and Excel files can save.',
          'Folder upload uses the browser’s folder picker (direct child workbooks only).',
          'Large workbooks may take time to read—wait for progress messages before clicking again.',
        ],
      },
    ],
  },

  // —— File requirements ——
  {
    id: 'supported-formats',
    title: 'Supported File Formats',
    section: 'File Requirements',
    blocks: [
      {
        kind: 'list',
        items: [
          'Excel workbooks: .xls, .xlsx, and .xlsm.',
          'Temporary lock files starting with ~$ are ignored.',
          'Property Matrix and Compliance folders: only workbooks directly inside the folder (not subfolders) are loaded.',
          'Compliance Workbooks need expected sheet names such as Property Control, Building Info, AMI & Unit Type Mapping—see “Reports by module”.',
        ],
      },
      { kind: 'note', text: 'Dates display as m/d/yyyy in the UI. Numbers are kept as in the source file (no extra decimal noise).' },
    ],
  },
  {
    id: 'file-naming',
    title: 'File Naming and Property Codes',
    section: 'File Requirements',
    blocks: [
      {
        kind: 'p',
        text: 'For report files (rent roll, deposits, AR aging, active residents, and similar), the tool assigns a property from the file name. Put the Voyager property code in the name, usually at the start.',
      },
      {
        kind: 'list',
        items: [
          'Example: b09 country club apartments_community rent roll.xls → property b09.',
          'Example: b51 glen ridge apartments_community rent roll.xls → property b51.',
          'The code is matched as a word in the name (split by spaces, underscores, hyphens, or dots).',
          'If you upload only one report and the name has no code, enter Property Code on that module’s settings (where offered).',
          'With a Property Matrix loaded, the tool can also match by property name in the file name when the code is missing (Dashboard option: “Match properties by name if code is missing”).',
        ],
      },
      {
        kind: 'note',
        text: 'Use the report type named in each module’s upload hint (e.g. community rent roll for Lease Charges—not delinquent/prepaid or applicant lists unless that module asks for them).',
      },
    ],
  },
  {
    id: 'reports-by-module',
    title: 'Reports by Module',
    section: 'File Requirements',
    blocks: [
      {
        kind: 'p',
        text: 'Below are the uploads defined in the tool for MRI BostonPost. RealPage uses the same modules but may use different column header settings (Rent Roll Unit/Tenant headers on some modules).',
      },
      {
        kind: 'list',
        items: [
          'Property: Property Matrix folder (required); Compliance Workbook folder (optional, limits which properties generate).',
          'Property Sources, Building, Unit Type, Unit Type Charges, Results & Reasons: Compliance Workbook folder.',
          'Unit: Compliance Workbook; for 50059 AffUnits also Rent Roll + SSN Extract per property.',
          'Resident: Rent Roll + All Active Resident per property (standard); 50059 flow uses ResResidents + SSN Extract.',
          'Roommate: All Active Resident report per property.',
          'Lease Charges: Community Rent Roll per property; optional SSN Extract for 50059; Go Live Date required.',
          'Security Deposit: Deposit on Hand report; Go Live Date and optional excluded deposit types.',
          'Charges & Prepayments: AR Aging report; Go Live Date and Charge Code setting from COA Mapping.',
        ],
      },
      {
        kind: 'list',
        items: [
          'Rent roll example (Lease Charges / Resident): b09 country club apartments_community rent roll.xls',
          'Active residents: b09 country club apartments_allactiveresidents.xls',
          'Deposits: b09 country club apartments_depositsonhand.xls',
          'AR aging: b09_country club apartments_aged receivable.xls',
        ],
      },
    ],
  },

  // —— Upload ——
  {
    id: 'upload-generation',
    title: 'Upload on the Dashboard (ETL Generation)',
    section: 'Upload Instructions',
    blocks: [
      {
        kind: 'steps',
        items: [
          { title: 'Use upload cards', text: 'Step 1 on the Dashboard has one card per shared source (Property Matrix, Compliance Workbooks, etc.). Drag files onto a card or click Select files.' },
          { title: 'Select folder', text: 'On folder-type cards, Select folder loads every workbook directly inside that folder and replaces the previous list for that card.' },
          { title: 'Clear', text: 'Use the clear control on a card to remove its files before a new run.' },
          { title: 'Property list', text: 'Under the cards, grouped properties show which codes were found. Fix file names if a property is missing.' },
        ],
      },
      {
        kind: 'list',
        items: [
          '“Match properties by name if code is missing”: looks up Property Code from the Property Matrix by Compliance Workbook property name; each lookup is logged.',
          '“Generate only uploaded properties”: Property ETL includes only properties that appear in uploaded Compliance Workbooks (when enabled).',
        ],
      },
      { kind: 'note', text: 'Different column layout? Use Layout Mapping (link under the upload cards).' },
    ],
  },
  {
    id: 'upload-module',
    title: 'Upload on a Module Page',
    section: 'Upload Instructions',
    blocks: [
      {
        kind: 'p',
        text: 'Each ETL module page lists the reports that module needs. If you already uploaded a shared file on the Dashboard, it appears here automatically.',
      },
      {
        kind: 'steps',
        items: [
          { title: 'Select files', text: 'Add one or more workbooks per upload slot. File names must include the property code unless you type Property Code in settings.' },
          { title: 'Select folder', text: 'For Resident, Roommate, Lease Charges, Security Deposit, and Charges & Prepayments, Select folder adds all workbooks in the folder to that slot—use a folder that contains only the correct report type.' },
          { title: 'Module settings', text: 'Fill Go Live Date, Property Code, or other options shown on the page before Generate.' },
          { title: 'Generate', text: 'Press Generate for this module. Review Result tabs per property and per output file.' },
        ],
      },
    ],
  },
  {
    id: 'upload-validation',
    title: 'Upload in ETL Validation',
    section: 'Upload Instructions',
    blocks: [
      {
        kind: 'steps',
        items: [
          { title: 'Data setup', text: 'Upload the Compliance Workbook (and optional Property Matrix). The page shows how many properties were created. Press Next.' },
          { title: 'Choose module', text: 'Use the left Project / Modules menu. Locked modules unlock after data setup.' },
          { title: 'Choose property', text: 'Use the Property drop-down at the top of Upload & validate.' },
          { title: 'Upload tiles', text: 'Each required Voyager or source report has a tile. Browse, drag-and-drop, or Choose folder where available.' },
          { title: 'Validate', text: 'When required files are present, press Validate. Status moves to passed, warnings, or errors.' },
        ],
      },
      { kind: 'note', text: 'Module status dots in the sidebar: not started, in progress, ready to validate, passed, warnings, or errors.' },
    ],
  },

  // —— Tool features ——
  {
    id: 'header-navigation',
    title: 'Header, Tool Menu, and Breadcrumbs',
    section: 'Tool Features',
    blocks: [
      {
        kind: 'list',
        items: [
          'Tool menu: switch ETL Generation vs ETL Validation; hover each to pick MRI BostonPost or RealPage.',
          'Help (?): opens this help window with search and articles.',
          'Breadcrumbs under the header show where you are (Home, module name, etc.).',
          'Release Updates (Help tab): build and workbook version dates — not shown in the top header.',
        ],
      },
    ],
  },
  {
    id: 'sidebar-status',
    title: 'Sidebar and Status Dots',
    section: 'Tool Features',
    blocks: [
      {
        kind: 'p',
        text: 'On ETL Generation, the left sidebar lists Dashboard, module groups (Property & Setup, Resident, Financial), and Mapping & Error.',
      },
      {
        kind: 'list',
        items: [
          'Green dot: module generated with no validation issues.',
          'Yellow dot: generated with validation warnings (review the Validation section on the module page).',
          'Red dot: run failed or blocking error.',
          'Legend at the bottom of the sidebar explains these three states.',
          'Error Tracking shows a count badge when issues are logged across modules.',
        ],
      },
    ],
  },
  {
    id: 'dashboard-features',
    title: 'Dashboard Buttons and Options',
    section: 'Tool Features',
    blocks: [
      {
        kind: 'list',
        items: [
          'Stepper (1–2–3): Upload Source Files → Select ETLs → Generate.',
          'Download ZIP: one ETL_Export.zip with a folder per property code (enabled after at least one ETL is generated).',
          'Select All / Clear All: toggles every ETL tile in step 2.',
          'ETL tiles: one checkbox per module; hover for a short summary.',
          'Generate ETLs: runs only selected modules that have their required uploads; shows a count pill.',
          'Results section after generate: summary per property; links to open module pages.',
        ],
      },
    ],
  },
  {
    id: 'module-pages',
    title: 'Module Page Sections',
    section: 'Tool Features',
    blocks: [
      {
        kind: 'list',
        items: [
          'Clear: removes generated results for this module so you can start fresh.',
          'Status badge: Generated / Generated with errors / etc. at the top right.',
          'Source files: uploads and module-specific settings (dates, property code, excluded types).',
          'Generate: runs this module only.',
          'Result: property pill tabs when multiple properties; ETL file tabs (e.g. CommUnits and AffUnits); editable grid with row numbers; mandatory columns highlighted.',
          'Validation: table of sheet/column/row issues; Open Error Tracking links to the full list.',
          'Download <property> ETLs / Download all properties: Excel outputs for the open module.',
          'Run log: expandable details from the macro-style run.',
        ],
      },
    ],
  },
  {
    id: 'mapping-tools',
    title: 'COA, Source to Voyager, and Layout Mapping',
    section: 'Tool Features',
    blocks: [
      {
        kind: 'list',
        items: [
          'COA Mapping: maps source chart-of-account lines to Voyager charge codes. “Is Suspense Charge Code” affects how Charges & Prepayments splits charges vs prepayments.',
          'Source to Voyager Mapping: mapping sets per module (e.g. lease charge columns, deposit types). Source column names must match your reports.',
          'Layout Mapping: when report columns are in non-standard positions or names, map them without changing Excel files.',
          'Error Tracking: searchable list of validation errors from recent runs.',
        ],
      },
    ],
  },
  {
    id: 'validation-ui',
    title: 'Validation Results Screen',
    section: 'Tool Features',
    blocks: [
      {
        kind: 'list',
        items: [
          'Upload & validate vs Results tabs on each module.',
          '“By property” card: property drop-down and status message; pick a property to load its grid.',
          'Summary box: property code and counts where configured.',
          'Grid toolbar: All / Errors / Passed row filters and search (does not change stored validation).',
          'Match columns: TRUE/FALSE pills compare Source to Voyager.',
          'Export: Download module, Export property workbook, Export all properties.',
          'Client Validation Report: combined report after modules are validated.',
        ],
      },
    ],
  },

  // —— Workflow ——
  {
    id: 'workflow-generation',
    title: 'End-to-End ETL Generation Workflow',
    section: 'Complete Workflow',
    blocks: [
      {
        kind: 'steps',
        items: [
          { title: 'Configure mappings', text: 'Set COA and Source to Voyager mappings; add Layout Mapping only if needed.' },
          { title: 'Dashboard upload', text: 'Load Property Matrix and Compliance folders; confirm properties listed.' },
          { title: 'Select modules', text: 'Tick all ETLs you need; generate in dependency order if your process requires (Property before downstream modules).' },
          { title: 'Generate', text: 'Run from Dashboard or per module. Fix any Validation errors or empty results.' },
          { title: 'Per-module review', text: 'Use property tabs and ETL file tabs; edit cells if the tool allows; re-generate if you change sources.' },
          { title: 'Download', text: 'ZIP from Dashboard or per-property downloads from Result. Import ETL_Export/<property>/ files into Voyager per your implementation steps.' },
        ],
      },
    ],
  },
  {
    id: 'workflow-validation',
    title: 'End-to-End Validation Workflow',
    section: 'Complete Workflow',
    blocks: [
      {
        kind: 'steps',
        items: [
          { title: 'Data setup', text: 'Load compliance (and optional matrix); press Next.' },
          { title: 'Each module', text: 'Upload & validate tab → pick property → upload reports → Validate.' },
          { title: 'Results tab', text: 'Pick property, review Source/Voyager/Match grid, filter rows, export if needed.' },
          { title: 'Client report', text: 'When modules are done, open Client Validation Report for a combined view.' },
        ],
      },
    ],
  },
  {
    id: 'gen-download',
    title: 'Download and Export Formats',
    section: 'Complete Workflow',
    blocks: [
      { kind: 'p', text: 'ETL Generation produces Excel files named like ETL_All_<SheetName>.xlsx under ETL_Export/<property code>/ inside the ZIP.' },
      { kind: 'p', text: 'Validation export buttons produce property workbooks or multi-property packages according to the active module’s sheet layout—use the same export names your implementation already uses from the macro workbook.' },
    ],
  },

  // —— Validation & errors ——
  {
    id: 'etl-validation-panel',
    title: 'Validation Panel on Module Pages',
    section: 'Validation & Errors',
    blocks: [
      {
        kind: 'p',
        text: 'After Generate, the Validation section lists issues found by the same rules as the Excel tool validators. Each row shows Sheet, Column, Row (when applicable), and Error message.',
      },
      {
        kind: 'list',
        items: [
          'Row 0 or blank row often means a file-level problem (missing column, bad date, wrong report type).',
          'Cell highlights in the Result grid match keys like row|column.',
          'Open Error Tracking to see errors across all modules and search or filter.',
        ],
      },
    ],
  },
  {
    id: 'common-etl-errors',
    title: 'Common ETL Messages and Fixes',
    section: 'Validation & Errors',
    blocks: [
      {
        kind: 'list',
        items: [
          'Unable to locate the Tenant or Unit column in the Rent Roll (Lease Charges, Boston Post): the file is not a community rent roll or column headers are not Apt Nbr/Unit/Tenant Name/Name in the first rows. Upload *_community rent roll.xls and remove other reports from the Rent Roll slot.',
          'Rent Roll headers not found (RealPage Lease Charges): set Rent Roll Unit Header and Tenant Header on the module to match your sheet (defaults Bldg/Unit and Name).',
          'None of the charge columns was found: Source to Voyager Mapping lease-charge rows must match rent roll header names (e.g. Rent, Subsidy).',
          'Go Live Date is not valid: enter a real date on the module settings.',
          'Property Code missing: add the code to the file name (e.g. b09 …) or type Property Code when only one file is loaded.',
          'Only prepayment or only charge ETL produced (Charges & Prepayments): check COA Mapping “Is Suspense Charge Code” and aging column mapping.',
        ],
      },
      {
        kind: 'note',
        text: 'Validation FALSE in ETL Validation means Source and Voyager values differ for that field—fix the source report, Voyager data, or mapping, then validate again.',
      },
    ],
  },

  // —— Troubleshooting ——
  {
    id: 'troubleshooting',
    title: 'Troubleshooting',
    section: 'Troubleshooting',
    blocks: [
      {
        kind: 'list',
        items: [
          'No properties listed after upload: check Property Matrix folder has workbooks; Compliance workbooks need Property Control!B3.',
          'Wrong property on a row: property came from file name—rename file to start with the correct code.',
          'Empty Result after Generate: read Validation and run log; often missing uploads, wrong report type, or failed property resolution.',
          'Folder upload picked unwanted files: clear the slot and use Select files with only the correct workbooks, or clean the folder.',
          'Module greyed out on Dashboard: missing required shared upload for that module.',
          'Slow or stuck: wait for parsing; very large workbooks take longer; avoid double-clicking Generate.',
          'Download blocked: allow downloads in browser settings for this site.',
          'Different source than macro: confirm Tool menu source matches the workbook you use in Excel (BostonPost vs RealPage).',
        ],
      },
    ],
  },

  // —— FAQ ——
  {
    id: 'faq',
    title: 'Frequently Asked Questions',
    section: 'FAQs',
    blocks: [
      {
        kind: 'list',
        items: [
          'Do I need both Property Matrix and Compliance Workbooks? Property requires the matrix; most other modules need compliance. Matrix is optional on many modules for code lookup only.',
          'Can I run one property at a time? Yes—upload reports for that property’s code only, or use property tabs after generate.',
          'Why are there two rent-roll-related uploads on Unit? Standard CommUnits use compliance only; 50059 AffUnits also need rent roll + SSN extracts.',
          'Can I edit the grid? Many module Result grids allow cell edits; validation runs again on export/download depending on module.',
          'Where do files go? Downloads save to your browser’s default download folder as ZIP or .xlsx.',
          'Is this the same as the Excel macro? The tool ports the macro logic; use the same source (BostonPost or RealPage) and mappings for matching output.',
          'What if my columns are renamed? Use Layout Mapping and Source to Voyager Mapping—do not expect the tool to guess unpublished column names.',
        ],
      },
    ],
  },

  // Keep legacy ids referenced elsewhere as aliases in sections where useful — merged into above; include val-report for validation section completeness
  {
    id: 'val-report',
    title: 'Client Validation Report',
    section: 'ETL Validation',
    blocks: [
      { kind: 'p', text: 'After you validate modules, open Client report from the Validation navigation. It aggregates module results for client-facing review and export.' },
    ],
  },
];

export const HELP_SECTIONS: HelpSection[] = [
  { id: 'getting-started', label: 'Getting Started', articles: ['how-to-use', 'first-time-checklist', 'browser'] },
  {
    id: 'file-requirements',
    label: 'File Requirements',
    articles: ['supported-formats', 'file-naming', 'reports-by-module'],
  },
  {
    id: 'upload-instructions',
    label: 'Upload Instructions',
    articles: ['upload-generation', 'upload-module', 'upload-validation'],
  },
  {
    id: 'tool-features',
    label: 'Tool Features',
    articles: ['header-navigation', 'sidebar-status', 'dashboard-features', 'module-pages', 'mapping-tools', 'validation-ui'],
  },
  {
    id: 'workflow',
    label: 'Complete Workflow',
    articles: ['workflow-generation', 'workflow-validation', 'gen-download'],
  },
  {
    id: 'validation-errors',
    label: 'Validation & Errors',
    articles: ['etl-validation-panel', 'common-etl-errors', 'val-report'],
  },
  { id: 'troubleshooting', label: 'Troubleshooting', articles: ['troubleshooting'] },
  { id: 'faq', label: 'FAQs', articles: ['faq'] },
];

/** Articles listed on the Home page of the Help window when search is empty. */
export const HELP_HOME_ARTICLES = [
  'how-to-use',
  'first-time-checklist',
  'file-naming',
  'upload-generation',
  'workflow-generation',
  'common-etl-errors',
  'upload-validation',
  'faq',
];

export const RELEASE_NOTES: ReleaseNote[] = [
  {
    version: APP_RELEASE_VERSION,
    date: APP_RELEASE_DATE,
    items: [
      'Help expanded with step-by-step guides, file naming, workflows, troubleshooting, and FAQs tied to this tool’s modules.',
      'Header: Help (?) only — version moved to this Release Updates tab.',
      'Dates show as m/d/yyyy; calendar control on date fields.',
      'Numbers keep the source value without floating-point noise.',
      'Lease Charges / deposit / aging: multi-sheet workbooks scan tabs when the engine loads all sheets.',
    ],
  },
  {
    version: VALIDATION_RELEASE_VERSION,
    date: VALIDATION_RELEASE_DATE,
    items: [
      'Validation: property drop-down, Results grid filters, and Building under Property & Setup.',
      'Client validation report and batch module workspace aligned with the Compliance Manager layout.',
    ],
  },
];