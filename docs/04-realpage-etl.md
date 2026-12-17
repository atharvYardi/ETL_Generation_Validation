# 04 - RealPage ETL generation (ETL Source selector)

The tool reproduces two macro workbooks. The header has an **ETL Source** selector next to the workbook chip:

| ETL Source | Workbook | Service |
|---|---|---|
| MRI BostonPost (default) | `Aff Implementation Tool - MRI Boston Post.xlsm` | `MriBostonPostEtlService` |
| RealPage | `Aff Implementation Tool_RealPage.xlsm` | `RealPageEtlService` |

The selection is remembered in the browser (`etl-generation-tool.etl-source.v1`). Changing it clears the generated results (the
chosen files stay) so the two sources never mix on screen.

## 1. Architecture

```
EtlSourceService (signal, header selector)
        |
EtlStateService.run()  --- options.source / values / coa / mappings of THAT source --->  worker
                                                                                           |
etl-engine.runModule(id, files, ..., options)  -->  etlServiceFor(options.source)  (factory)
                                                      |-- MriBostonPostEtlService  -> modules/*.etl.ts   (unchanged)
                                                      '-- RealPageEtlService      -> realpage/*.realpage.ts (+ shared generators)
```

* `core/etl/sources/etl-source.ts` - `EtlSource` type, selector entries.
* `core/etl/sources/etl-service.ts` - `EtlService` strategy interface (`builderFor`, `isImplemented`).
* `core/etl/sources/etl-service.factory.ts` - `etlServiceFor(source?)`; missing/unknown = MRI BostonPost; lazy singletons.
* `core/etl/sources/mri-boston-post-etl.service.ts` - the original `BUILDERS` table, moved verbatim.
* `core/etl/sources/realpage-etl.service.ts` - RealPage table.
* `core/etl/realpage/*` - RealPage generators, templates, mapping sets, module catalogue.
* Per-source user data: mapping tables (`MappingService`) and COA Mapping (`CoaService`) have **separate stores**
  (Boston keys unchanged: `etl-generation-tool.mappings.v1`, `etl-generation-tool.coa.v1`; RealPage:
  `...mappings.realpage.v1`, `...coa.realpage.v1`). Editing one never changes the other.
* `moduleFor(source, id)` (`realpage/realpage-registry.ts`) returns the module definition of a source. For MRI BostonPost it
  returns the original `MODULES` object, so the Boston pages are rendered from exactly the same data as before.

### Isolation rules

* The two services never call each other. `RealPageEtlService` reuses a Boston **generator function** only where the RealPage
  macro is identical (verified procedure by procedure, only `Exists`/`exists` casing and labels differ): Property, Building,
  Sources_Reasons (Property Sources, Results & Reasons), UnitType, UnitTypeCharges, Unit.CommUnits and Resident50059. A change
  to those generators affects both sources - that is the price of one copy of identical logic.
* Everything else (Resident, Roommate, Lease Charges, Security Deposit, Charges & Prepayments, AffUnits) has its own RealPage
  generator that no Boston code imports.
* Shared plumbing edits are additive: `RunOptions.source`, `EtlTable.formats`, `EtlSheetBuilder(sheet, template?)`,
  `ModuleOptionDef.defaultValue/when`, `MappingSetDef.targets`.

## 2. VBA procedures of `Aff Implementation Tool_RealPage.xlsm` -> Angular

| VBA module | Procedures | Angular implementation |
|---|---|---|
| `Resident.bas` | `Pull_Mapped_Columns_To_ETL_Tenant`, `PopulateAddressFromSecondFile`, `PopulateFromThirdReport`, `FixLeaseDates`, `ParseTenantName`, `GetHeaderRowFromMappings`, `CleanExtRefTenantIdColumn`, `IsExtRefTenantIdColumn`, `GetPreferredTenantSourceName`, `GetFirstMappedSourceFound`, `FindHeaderColumnSmartExact`, `CleanText` | `realpage/resident.realpage.ts` (`buildResidentsRealPage`: `primaryPass`, `addressPass`/`indexCommUnits`, `thirdReportPass`, `fixLeaseDates`, `headerRowFromMappings`, `smart`, `cleanText`, `isExtRefHeader`) |
| `Resident.bas` | `Generate_ETL_ResTenants_CSV_Direct`, `Clear_ETL_ResTenants` | `ExportService` (xlsx download), `EtlStateService.reset` |
| `Sheet15` (ETL_ResTenants) | `Worksheet_Change`, `HandleNameProcessing`, `HandleExtRefTenantId`, `HandleStatusColumn`, `AutoFillLeaseAndMoveDates(Safe)`, `LastDataRowInTwoCols`, `GetLastUsedRowSafe`, `GetColumnNumber` | `TenantRow`, `onWrite`, `processName`, `processExtRef`, `processStatus`, `autoFill` in `resident.realpage.ts` (event handler modelled as a per-row call after every cell write) |
| `Sheet15` | `HandleValidation`, `ValidateRequiredCell`, `ValidateETLTenantSheet`, `ClearAllValidationHighlights`; `modErrorLog.*` | `validation/table-validator.ts` + Error Tracking page (cell highlighting is not reproduced) |
| `Resident50059.bas` | `Pull_AffResident_From_Report`, `NormalizeFullNamePart`, `BaseNameToken`, `BuildNameKey`, `FindHeaderRow`, `FindHeaderColumn`, `Update_Report_From_AffResident`, `Clear_*` | shared `modules/resident50059.etl.ts` (identical macro) |
| `Roommate.bas` | `Pull_ResRoommates_Full_WithNames`, `NormalizeHeaderForMatch`, `FindHeaderColumnSmartExact/Partial`, `CleanString`, `FormatPhoneUS`, `PhoneDigitsOnly`, `StripToAlphanumeric`, `GetSourceHeaderFromMap` | `realpage/roommate.realpage.ts` + `realpage-headers.ts` + `realpage-utils.ts` |
| `LeaseCharges.bas` | `Generate_ETL_ResLeaseCharges_Sheet`, `IsHeaderValue`, `CleanUnitCode`, `ClearFilterDataLC` | `realpage/lease-charges.realpage.ts` (`buildLeaseChargesRealPage`, `cleanUnitCodeLc`, `splitLeaseTenantName`) |
| `SecurityDeposit.bas` | `PullSecurityDepositData`, `FindHeaderRow`, `MapSourceHeaders`, `GetColumnIndex`, `GetSourceColumnFromMapping`, `GetColumnIndexFromMapping`, `BuildTenantCode`, `GetNumericValue`, `FormatPostMonth`, `FormatInvoiceDate` | `realpage/security-deposit.realpage.ts` (`findDepositHeaderRow`, `mapDepositHeaders`, `depositColumnIndex`, `sourceColumnFromMapping`, `buildTenantCode`, `depositAmountOf`, `postMonthValue`, `invoiceDateValue`) |
| `ChgPrepay.bas` | `PullChgPrepayToETL_FinCharges`, `LoadCOAMapping`, `FindHeaderAndMapColumns`, `GetMappedValue`, `GetVoyagerAndSubsidy`, `FormatPerson` | `realpage/charges-prepay.realpage.ts` (`buildChargesPrepayRealPage`, `loadRealPageCoa`, `findChgPrepayHeaders`, `readChgPrepayColumns`, `formatPerson`) |
| `AffUnit50059.bas` | `Generate_ETL_AffUnits_Sheet`, `CleanCurrencyToInteger`, `GetFirstNonEmptyPath`, `FindHeaderColumn`, `CleanUnitCode` | `realpage/aff-units.realpage.ts` (`buildAffUnitsRealPage`, `buildUnitModuleRealPage`); `cleanCurrencyToInteger` / `cleanUnitCode` / `tenantKey` come from the Boston module (identical) |
| `Unit.bas` | `Generate_ETL_CommUnit_Sheet`, `GetBuildingCode`, `GetNumericPart`, `CleanUnitCode`, `FindHeaderColumn(Contains)`, `CleanState` | shared `modules/unit.etl.ts` |
| `Property.bas`, `Building.bas`, `Sources_Reasons.bas`, `UnitType.bas`, `UnitTypeCharges.bas` | `Populate_ETL_*` and helpers | shared `modules/*.etl.ts` (identical macros) |
| `Common.bas` | `CleanTrim`, `FindHeaderRow(Dynamic)`, `FindHeaderColumn(Dynamic)`, `StripToAlphanumeric`, `Select*Path*` | `vba-helpers.ts`, `realpage-utils.ts`; the path pickers are the upload cards |
| `Main_Filter.bas`, `ThisWorkbook`, every `Generate_*_CSV_Direct`, `Clear_*`, `ClearFilterData*` | run/clear/export buttons | `EtlStateService.run/runSelected/reset`, `ExportService` |

## 3. What differs from MRI BostonPost

| Module | RealPage macro |
|---|---|
| Resident | Mapped Rent Roll columns (`Bldg/Unit`, `Name`, `Move-In`, `Lease Start`, `Lease End` ...), filters: `Sub Journal = RESIDENT` (if the column exists) and the status column contains `Occupied` (setting, default `Unit/Lease Status`); head of household of the **Contact Level Contact report** matched on Unit + First + Last name (Unit # / First Name / Last Name, then First + Last when the report's unit is blank); address from the CommUnit ETL file |
| Roommate | Contact Level Contact report, same match key table as Resident |
| Lease Charges | Rent Roll Unit / Tenant header names are settings (default `Bldg/Unit`, `Name`); up to 12 charge columns, each with Subsidy and "Applicable for 50059" flags |
| Security Deposit | Column mapping table (13 fixed targets), three Charge Codes and a free-text Post Month setting; one row per resident and Security / Pet / Other amount above 0 |
| Charges & Prepayments | Five mapped AR Aging columns found in one header row; COA Mapping has a free-text **Suspense Charge Code**; a row can feed both FinCharges and FinPrePayments |
| AffUnits | Rent Roll Unit / Tenant header names are settings (default `Bldg/Unit`, `Name`) instead of a list of known names; Contract_Rent matches column C of the AMI sheet |

## 4. Field mappings and transformations

### Resident (ETL_ResTenants)

Mapping set `resident-columns` (Resident_Filter!S5:T28), source -> target, one source may feed several targets:

| Source (default) | Target |
|---|---|
| Bldg/Unit | Unit_Code |
| Name | First_Name, Last_Name |
| Middle Name | Middle_Name |
| Address_1 / Address_2 / City / State / Zip_Code | Address1 / Address2 / City / State / Zipcode |
| E-mail | Email |
| Home Phone / Cell Phone | Phone_Number_2 / Phone_Number_4 |
| Move-In | Move_In_Date |
| Lease Start / Lease End | Lease_From_Date / Lease_To_Date |
| Move-Out | Move_Out_Date |
| (blank) | Status, Ext_Ref_Tenant_Id, Social_Security_Number, Phone_Number_1/3, Lease_Sign_Date, Notice_Date |

Match key `resident-keys` (Resident_Filter!N14, P14, Q14): `Unit #`, `First Name`, `Last Name` of the Contact Level Contact report.

Transformations (every cell write runs the Sheet15 handlers in this order):

1. **Name**: `Last_Name [+ ", " + First_Name]` split on `,`; last = part 1, first = first word of part 2 plus the second word only when it is longer than one letter.
2. **Dates**: blank `Lease_Sign_Date` = `Move_In_Date`; blank `Lease_To_Date` = `Lease_From_Date` + 12 months; blank `Notice_Date` = `Move_Out_Date` - 1 month (derived dates are real dates).
3. **Ext_Ref_Tenant_Id** = letters and digits of `Unit_Code & Last_Name & First_Name`.
4. **Status** (needs first and last name): 0 without a move-out date; with one 1 when it is not after today, else 4 (a text date always gives 4, like VBA's String-vs-Date comparison).
5. **FixLeaseDates**: blank `Lease_From_Date` = `Move_In_Date` (only rows down to the last row that has a Lease_From_Date); blank `Lease_To_Date` = From + 12 months.
6. **Contact report**: Middle_Name = capital initial; other mapped columns are copied as text.
7. **CommUnit file**: Address1/Address2/City/State/Zipcode by `Unit_Code` + `Property_Code`.
8. **CleanExtRefTenantIdColumn**: `Ext_Ref_Tenant_Id` letters and digits only.

### Roommate (ETL_ResRoommates)
Everyone in the Contact Level Contact report except the head of household, with Ext_Ref_Tenant_Id of the head, Roommate_Occupant 0 adult / -1 minor, Occupant_Type 1 / 2, per-property Ext_Ref_Roommate_Id, phones as `(nnn) nnn-nnnn` text, SSN and e-mail from the `resident-columns` mapping.

### Lease Charges (ETL_ResLeaseCharges)
One row per non-zero charge column per tenant: `Ext_Ref_Tenant_Id` (letters/digits of unit + last + first), `Charge_Code` (mapping), `Amount`, `From_Date` = first day of the Go Live month, `Is_Hold` = -1 for subsidy codes. Vacant / repeated header rows are skipped; with an SSN Extract, head-of-household tenants only get codes flagged "Applicable for 50059".

### Security Deposit (ETL_FinDeposits)
Header row = first row (1-50) with at least two columns containing `Resident HouseHold Name`, `Unit Number` or `Required ... Deposit`; five header rows are combined per column. Targets: DepositNumber, Security / Pet / Other Deposit Amount (an amount above 0 makes a row with the matching Security / Pet / Other Charge Code setting), FromDate, ToDate, Post_Month (setting), Invoice_Date, Notes, Company, FundingEntity, Resident Name, Unit Code. `Tenant_Code` = letters/digits of unit + last + first (`BuildTenantCode`). `IsReverse_JE` = 1, `Notes` defaults to `Beginning Balance Deposit`.

### Charges & Prepayments (ETL_FinCharges, ETL_FinPrePayments)
Mapped columns Unit Code, Resident Name, Charge Code, Charge Amount, Prepayment Amount; charge dated the day before Go Live, Post Month first day of the previous month; COA Mapping gives the Voyager code, subsidy flag and suspense charge code (unmapped codes are reported once each).

### AffUnits (ETL_AffUnits)
Unit_Code (`CleanUnitCode`), Bedrooms, Property_Code, Utility_Allowance (`CleanCurrencyToInteger`, text), Is_Mobility/Hearing/Visually_Impaired = `Y` from the accessibility text; with Rent Roll + SSN Extract: Alternate_Id (Aff Unit of the head of household matched on `last|first`), Contract_Number (Baseline!A1 characters 203-213) and Contract_Rent (Market Unit Rent).

## 5. VBA features that need an Angular-specific alternative

| VBA | Angular |
|---|---|
| `Workbooks.Open` on typed paths, `Dir`, folder pickers | `<input type=file>` upload cards; workbooks read by SheetJS in a Web Worker |
| Worksheet as working storage + `Worksheet_Change` events | In-memory `TenantRow` with the handlers called after each write; `EtlSheetBuilder` for the other sheets |
| `Scripting.Dictionary` (binary compare, insertion order) | `Map` with the same key casing rules |
| Cell number formats (`@`, `mm/dd/yyyy`) deciding text vs date | `forceText` flag + `assignLikeExcel` coercion; per-sheet `formats` in `realpage-templates.ts` |
| `MsgBox`, `On Error` | `ErrorEntry` issues + run log, errors never abort other files |
| `Application.Run` per module, CSV/xlsx `SaveAs` | `EtlStateService.runModules`, `ExportService` (xlsx / ZIP) |
| Cell highlighting, `Error_Tracking` sheet | Error Tracking page; highlights not reproduced |
| `Date` / `Now` | `today` option (tests) or the system date |

## 5a. Tool addition: Compliance Workbooks without "Market Unit Rent"

The macros (Unit.bas, UnitType.bas, AffUnit) stop with "column not found" when "AMI & Unit Type Mapping" has no "Market Unit Rent" column
(the AWI management client's workbook has "Basic Unit Rent" / "Note Rent"). For RealPage only, the setting *Rent column when "Market
Unit Rent" is missing* (default `Basic Unit Rent`; `realpage/rent-column.ts`) makes that column be read as the Market Unit Rent, and
the run log says so. Workbooks that have "Market Unit Rent" are never touched. MRI BostonPost keeps the macro's behaviour.

## 5b. Tool additions: building number in the unit, repeated header line

* **Building number.** A Rent Roll that gives `1-00 FUL1A` in the unit column (building + unit) is written as Unit_Code `FUL1A`
  (`unitWithoutBuilding` in `realpage-utils.ts`), because the Voyager unit code / Compliance Workbook unit has no building number.
  The macro copies the cell unchanged. Only a leading token of letters/digits with a hyphen followed by a space is removed
  (`1-00 `, `B-2 `); plain units (`101`, `FUL1A`) are never changed. It is applied the same way in Resident, Roommate, Lease Charges,
  Security Deposit, Charges & Prepayments and AffUnits, so Ext_Ref_Tenant_Id / Tenant_Code / PERSON keys still match across ETLs.
* **Header line as data.** `GetHeaderRowFromMappings` takes the first cell that merely *contains* each mapped header, so a title line
  ("... Unit ... Report") can be chosen and the real header line (`Unit | Name | Move in`) is then written as a resident. The tool now
  uses the row whose cells equal the mapped headers when that row matches more of them, and never writes a row whose tenant text is the
  mapped tenant header itself.

## 6. Known limits (disclosed)

* Excel parity has not been verified against macro output (no Excel and no RealPage sample inputs were available); the specs use synthetic inputs built from the VBA.
* Duplicate / phone-duplicate highlighting and the Error_Tracking sheet are not reproduced.
* FixLeaseDates only fills rows down to the last row that has a Lease_From_Date (the macro's limit); rows left blank are counted in the log.
* RealPage Resident 50059 uses the Boston `Resident50059` generator (identical VBA).
* The CommUnit property comparison in the Resident address step is case-insensitive (the macro is case-sensitive).
* Security Deposit header detection is as strict as the macro; reports with other header names fail with the macro's message.
* The macro's stray "Source Columns" key is ignored.
