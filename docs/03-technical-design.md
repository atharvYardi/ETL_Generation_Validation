# 03 - Technical design

Project: `ETL Tool/etl-generation-tool` (Angular 21, standalone components, signals, OnPush, lazy routes, Vitest). Run with `npm install`, `npm start`; tests `npm test`.

## Architecture

```
src/app/
  app.ts, app.config.ts, app.routes.ts      root, router (lazy loadComponent per feature)
  layout/shell.*                            Compliance Manager shell: 68px #005db9 header, 240px sidebar, status dots
  core/                                     (singleton, no UI)
    models/etl.models.ts                    EtlTable, ErrorEntry, ModuleDef ...
    etl/
      sheet-grid.ts, source-book.ts         Excel object-model facade over SheetJS (Cells, End(xlUp), MergeArea)
      vba-helpers.ts                        CleanTrim, FindHeaderColumn, SmartExact ... (ports of Common.bas / Property.bas)
      etl-template.ts, etl-templates.generated.ts   14 ETL sheet layouts generated from the workbook
      modules/*.etl.ts                      one pure function per macro (property, sources-reasons ...)
      etl-engine.ts                         dispatch, Dir(*.xls*) semantics, progress, validation
      etl.worker.ts                         Web Worker: run + xlsx export
      module-registry.ts                    modules A-L, inputs, outputs, status
    validation/                             validation-rules.ts (from Sheet modules), table-validator.ts
    mapping/                                mapping.models.ts (workbook defaults), mapping-validator.ts, mapping.service.ts
    export/xlsx-writer.ts                   .xlsx writer, Error_Tracking layout
    services/                               etl-state (signals store), etl-runner (worker), folder (File System Access), export, toast
  shared/                                   data-grid (virtual scroll), upload-card (folder/file/drag-drop)
  features/                                 home, module (one page for A-L), mappings, errors, downloads
```

Core / Shared / Feature split is by folder with standalone components (the current Angular style) rather than NgModules. Each ETL module A-L is a
route (`/modules/:id`) driven by `module-registry.ts`, backed by its own pure transformation file under `core/etl/modules/`.

## Data flow

1. User selects a folder (File System Access `showDirectoryPicker({mode:'read'})`, fallback `<input webkitdirectory>`) or drops files. Only direct `*.xls*` files are used, like `Dir(folder\*.xls*)`.
2. `EtlStateService.run(id)` reads the `File`s into ArrayBuffers and posts them (transferred, not copied) to the worker.
3. The worker parses each workbook one at a time (progress per file), runs the module function, then the table validator, and posts the result.
4. UI shows the table in the virtual-scroll grid (only visible rows in the DOM), errors highlighted by `row|column`.
5. Export builds the `.xlsx` in the worker and writes it into the user-selected output folder (`getFileHandle(name,{create:true})` + `createWritable()`, the Waitlist pattern), or downloads when the browser has no folder access.

Property filtering: after generation the property list (from `Property_Code`) can be unchecked; excluded properties are removed from the preview and the download.
Batch: "Run selected" runs the checked modules one after another (the Main_Filter checkbox flow); all properties found in the uploaded folder are processed together, as in the macro.

## Single ETL workflow (no separate 50059 / AffUnit screens)

There is no 50059 page and no AffUnit Filter page. Every module uses the same page. Conditional sections are driven by
`ModuleInputDef.when` in `module-registry.ts`:

- **50059 section**: shown when the "This is a 50059 property" box is ticked (Resident, Unit, Lease Charges). It adds the 50059 uploads (ResResidents ETL file, SSN extraction file).
- **AffUnit section**: shown when the AffUnits object is ticked on the Unit module. It adds the Compliance Workbook Report, plus the Rent Roll and SSN extract only when 50059 is also ticked.
- `EtlStateService.visibleInputs()` is the single source of truth for what is shown and what `canRun` requires.
- **Dashboard = Main_Filter.** The Property Matrix folder (C8) and Compliance Workbook folder (C13) are uploaded once on the Dashboard into `EtlStateService.shared` and used by every module through `ModuleInputDef.shared`. Modules never ask for them again; they only show a pointer to the Dashboard when a folder is missing. The seven ETL-object checkboxes are `EtlStateService.selected`.
- **50059 mode (Resident).** With the box ticked only the ResResidents ETL file and the SSN Extraction file are shown (`when: ['50059']`; the standard uploads carry `when: ['standard']`). `resident50059.etl.ts` ports Resident50059.bas: ResResidents file -> A:D, SSN extract sheet "Pivot" (Head of Household, name key) -> E:H, compare, then the Update step writes the flagged values back. The output is the updated ResTenants ETL; nothing else is produced. The workbook runs the Update step from a second button; the tool runs both in one pass.
- `NormalizeName` (used by the Update step's name fallback) is called in Resident50059.bas but is not defined in any extracted module; `NormalizeFullNamePart` is used in its place.

## Dates

Dates are rebuilt from the Excel serial and number format (never SheetJS `cellDates`, which shifts by time zone), held as
JS `Date` objects whose UTC fields are the wall-clock date, and written back as serials with the template's number format.

## Populate Template

`/populate-template` (also a button on each module page). Twelve types map to workbook ETL sheets (`template-catalog.ts`).
Blank template: title row + headers + formats from the workbook. Sample template: illustrative values (the workbook contains no
sample data), with a "Read Me" sheet saying so. Auto Populate runs the ported macro (Buildings and Result Codes today); other types
show "template only" until their macro is ported. Preview uses the virtual grid; Download writes the populated sheet.

## COA Mapping page

`/coa-mapping`, store in `core/coa/coa.service.ts` (localStorage). Source Charge Code, Voyager Charge Code, Is Subsidy, Is Suspense come from the
workbook sheet; Charge Description and Charge Type were added at the request of the screen specification and are not read by any macro.
The Notes use the workbook text from `COA Mapping!H4:H5` verbatim.

## Mapping engine

`MAPPING_SETS` hold the workbook's mapping tables as defaults. `MappingService` edits rows, validates (required, duplicate, unknown target, blank), persists in `localStorage`,
imports/exports JSON and xlsx, and produces the Mapping Report. The ported modules A, B, G use fixed header names exactly like the macros, so they do not depend on mappings.

## Database / schema

None needed: all state is in memory (signals); mappings use `localStorage`. The output "schema" is the set of ETL sheet layouts in `etl-templates.generated.ts`.

## Performance

Parsing, transformation, validation and xlsx writing run in a Web Worker; large buffers are transferred. Grids and the error list use CDK virtual scrolling. `engine.spec.ts` runs
120,000 Property Matrix rows through parse + transform + validate in the test suite (about 8 s for the whole suite including an xlsx round trip on Node).

Optimisations: only the needed sheets are parsed (matrix: first sheet; compliance: Property Control, Sources, Results & Reasons, Building Info; SSN: Pivot); files are read in parallel;
the worker keeps an LRU cache (24) of parsed books keyed by name|size|lastModified, so running several ETLs over the same folders parses each file once.

## Tool additions beyond the macros (all logged)

- **Property Code lookup** (`property-lookup.ts`): the macros read the code from `Property Control!B3` and silently skip Sources/Results when it is blank (Building writes 0). When B3 is blank
  the tool can take the code from the Property Matrix (matched by property name in the file name, then by building address). Dashboard toggle, default on; each use is written to the run log, and
  an unresolved workbook is reported in Error Tracking instead of being skipped silently.
- **CONAM matrix layout** (`property.etl.ts`): when `Property Code` is absent but `Property_Code` exists, aliases are used (`Street Address`, `City`, `State`, `Zip`); program columns
  `LIHTC`, `RD`, `Other/ Local Programs` and the last `HUD` column feed the affordable flag and Project_Type (HUD->A, LIHTC->B, RD->E is an assumption); numeric 0 counts as "none".

## Unit Type, Unit Type Charges, Unit (CommUnits)

Ported from `UnitType.bas`, `UnitTypeCharges.bas` and `Unit.bas` (`modules/unit-type.etl.ts`, `unit-type-charges.etl.ts`, `unit.etl.ts`), all reading the Compliance Workbook folder:

- **Unit Type**: `AMI & Unit Type Mapping` row 1 headers (contains-match), one entry per Voyager Unit Type; several different rents or SQFT values for a type give 0 (keys are compared as text, as the macro's dictionary does); blank description is built from the Property Matrix name.
- **Unit Type Charges**: Application (-2), Move-In (-1) and Move-Out (0) sections of `Unit Type Charges`, repeated for every unit type of the workbook, column C cleanup and sort by UnitType_Code.
- **Unit (CommUnits)**: AMI rows + `Building Info` (city, state, ZIP, street); Address_1 by city-based extraction then the unit-label fallback. The macro's state/ZIP fallback reads the AMI sheet at the Building Info "Building Address" column number; this is reproduced.
- When `Property Control!B3` is blank the Property Matrix lookup supplies the code (also used where the sheet's own "Property Code" column reads 0). AffUnits is not ported.

## Multiple files, multiple properties, export layout

- **Upload**: every input takes many workbooks (drag and drop, "Select files"/"Add files", or a folder). Files are appended and de-duplicated by name|size|date; a folder pick replaces the list; each file can be removed. Nothing is overwritten.
- **Grouping preview** (`scanFiles` in `etl-engine.ts`, run in the worker): each file is assigned a property - Compliance Workbook: `Property Control!B3`, else the Property Matrix lookup; reports: a Property Matrix code at the start of the file name, else the name lookup, else a leading code like `b09`. Files that cannot be placed are listed and their rows go to `_Unassigned`.
- **Property of an output row**: the `Property_Code` column; sheets without one (Unit Type Charges) carry `EtlTable.owners`, filled by the builder.
- **Run**: one worker job per module; progress reads "Processing Property i of n: <file>" (one Compliance Workbook = one property). Several modules run one after another with an overall "Module i of n" bar.
- **Export layout** (`core/export/export-plan.ts`): `ETL_Export/<Property Code>/<ETL file>.xlsx`, one file per property and ETL sheet that has rows (empty sheets are skipped, as the macro does). Only ETL files are included.
  - Output folder chosen (File System Access): the folders are written into it; sizes are read back.
  - No output folder: one file downloads as is; several download as `ETL_Export.zip` (a browser cannot create folders).
  - Download All: always `ETL_Export.zip` with a folder per property (store-only ZIP writer, `zip-store.ts`); with an output folder the folders are written as well.
- **Verification** (`bundle.ts`, in the worker): each workbook is re-opened and its row count compared with what was planned; the ZIP central directory is read back and compared with the file list. A file that fails is not handed over and is reported.
- **Security Deposit** (`modules/security-deposit.etl.ts`, from `SecurityDeposit.bas`): the macro's C8/C11/C13 cells become the uploaded reports, a per-report property code (file name, else Property Matrix, else the Property Code setting for a single report) and a Go Live Date setting (`ModuleDef.options`). Deposit types are read from the report (Include = Yes, minus "Deposit types to leave out"); Charge Codes come from the COA Mapping page (source name, then Voyager name = the page's Charge Description). An included type without a code is skipped with an Error Tracking entry (the macro stops).
- **Resident (standard)** (`modules/resident.etl.ts`, from `Resident.bas` + the Sheet15 `Worksheet_Change` handlers): rent roll + active report (paired by file name per property) + optional CommUnit file for addresses. Columns come from the Resident mapping page; the Sheet15 handlers (name split, Ext_Ref, Status 0/1/4, Lease_Sign/To, Notice) are simulated per written cell. Head of household details (phones, email, SSN) come from the third pass over the active report; `ETL_ResTenants` is validated (`validateResTenants`).
- **Roommate** (`modules/roommate.etl.ts`): household members except the head of household, per file/property.
- **Lease Charges** (`modules/lease-charges.etl.ts`, from `LeaseCharges.bas`): charge columns from the Lease Charge mapping (flags subsidy / for 50059), From_Date = first of the Go Live month, optional SSN Pivot sheet limits 50059 heads of household to charges flagged for 50059.
- **Charges & Prepayments** (`modules/charges-prepay.etl.ts`, from `ChgPrepay.bas`): A/R aging to `FinCharges` (COA suspense blank) and `FinPrePayments` (suspense Yes/No). Settings: Go Live Date, Property Code, optional PERSON prefix. COA Mapping rows supply Voyager code, subsidy and suspense. A receivable type missing from the COA leaves OFFSET blank and adds an Error Tracking entry.
- **Not covered**: Resident (50059) pairs one ResResidents file with one SSN file, so it accepts one of each per run. AffUnits is not ported.

## Parity and verification

Parity is argued from the VBA source and covered by unit tests built from the VBA rules. It has **not** been verified against real Excel output: the workbook has no sample data,
and no macro was run. Known approximations: Excel's string-to-number coercion is modelled for plain numerics only (dates and thousands separators are not coerced);
the macro's cell colouring is represented by highlighted grid cells; MsgBox messages become run-log and Error Tracking entries.
