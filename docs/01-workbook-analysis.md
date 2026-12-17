# 01 - Workbook analysis

Source: `Aff Implementation Tool - MRI Boston Post.xlsm` (VERSION 07-Jul-2026). Extracted with `_analysis/extract_all.py`
(VBA through oletools, sheets through openpyxl). Raw VBA is in `_analysis/vba/`, sheet inventory in `_analysis/sheet-inventory.json`.

The workbook is a macro tool: the user types folder/file paths into filter sheets, runs a macro per ETL object, and the macro fills an
`ETL_*` sheet. A second macro then copies that sheet to `ETL_All_<Name>.xlsx`. All ETL sheets are empty templates in the file, so the
workbook contains **no sample inputs and no expected outputs**.

## Sheets

| Sheet | Code name | Role |
|---|---|---|
| Main_Filter | Sheet14 | Folder inputs (C8 Property Matrix, C13 Compliance Workbook folder) and ETL object checkboxes AB2:AB8 |
| AffUnit_Filter | Sheet18 | Unit Directory: Compliance Workbook Report (A8), Rent Roll (A13, 50059 only), SSN Extract (A18, 50059 only) |
| Resident_Filter | Sheet2 | Rent Roll (A8), All Active Resident (A13), CommUnit ETL file (A18), column mapping S/T, key columns N/P |
| 50059_Residents | Sheet11 | ResResidents ETL file (A8), SSN Extraction file (A13) |
| Aff_Resident (hidden) | Sheet13 | First/Last/Middle name + SSN lists (ETL file and SSN extraction) |
| Lease Charges | Sheet25 | Rent Roll (A8), Property Code (A11), Go Live Date (A13), SSN extract (A16), settings table O7:T10 |
| Security Deposit | Sheet27 | Deposit on Hand report (A8), Property Code (A11), Go Live Date (A13), settings table O7:R11 |
| ChgPrepay | Sheet17 | AR Aging report (A8), Property Code (A12), Go Live Date (A16), column map P8:Q12 |
| COA Mapping | Sheet6 | Source Charge Code to Voyager Charge Code, Is Subsidy, Is Suspense (row 2 headers, data from row 3) |
| Error_Tracking | Sheet1 | Sheet, Column, Row, Error Logs (hyperlink to the cell) |
| ETL_* (14 sheets) | see below | Output templates: row 1 title, row 2 headers, data from row 3 |

Main_Filter checkbox to ETL object: AB2 CommProp, AB3 ResSourceNames, AB4 Aff_Building, AB5 ResUnitTypes, AB6 ResUnitTypeDetails, AB7 CommUnits, AB8 Rescancelreasons.

## Output sheets

Headers are generated into `src/app/core/etl/etl-templates.generated.ts` by `_analysis/export_templates.py` (single source of truth; do not retype).
Column counts: CommProp 47, ResSourceNames 4, Rescancelreasons 8, Aff_Building 23, ResUnitTypes 15, ResUnitTypeDetails 17, CommUnits 49,
AffUnits 39, ResTenants 94, ResRoommates 35, ResLeaseCharges 16, FinDeposits 14, FinCharges 57, FinPrePayments 18.

Text-format ('@') columns (no numeric coercion when the macro writes a string): AffUnits.Unit_Code; ResTenants.Property_Code, First_Name, Last_Name,
Social_Security_Number, Address1, Address2, City, State, Zipcode, Email, Move_In_Date, Lease_From_Date, Lease_To_Date; ResRoommates.Tenant_Code, Unit_Code,
Ext_Ref_Roommate_Id; ResLeaseCharges.Tenant_Code, Property_Code; FinDeposits.Property_Code; CommProp.ZipCode. Every other column is General, so a numeric-looking
string written by the macro becomes a number (e.g. property code `123`).

## Macro modules (47 VBA components)

| Module (lines) | Procedures |
|---|---|
| Common (756) | CleanTrim, AlphanumericOnly, FindHeaderRow/Column (+Dynamic), folder/file pickers |
| Main_Filter (252) | Populate_ETL_Templates, Export_ETL_Templates_CSV, Clear* |
| Property (1000) | Populate_ETL_CommProp, FindHeaderColumnSmartExact, FindHeaderRowSmart, Generate_ETL_All_CommProp_CSV_Direct |
| Sources_Reasons (806) | Populate_ETL_ResSourceNames, Populate_ETL_ResCancelReasons, ExportSheetToCSV |
| Building (820) | Populate_ETL_Aff_Building, CleanState, FormatDate |
| UnitType (966), UnitTypeCharges (902) | Populate_ETL_ResUnitTypes, Populate_ETL_ResUnitTypeDetails (AMI sections, charge sections) |
| Unit (1676) + Sheet18 | Generate_ETL_CommUnit_Sheet, GetBuildingCode, Generate_ETL_AffUnits_Sheet |
| Resident (1714), Resident50059 (1178) | Pull_Mapped_Columns_To_ETL_Tenant, address/third-report fill, ParseTenantName, SSN/name-key matching |
| Roommate (1666) | Pull_ResRoommates_Full_WithNames |
| LeaseCharges (884) | Generate_ETL_ResLeaseCharges_Sheet |
| SecurityDeposit (1276) | Generate_ETL_FinDeposits_Sheet |
| ChgPrepay (3138) | PopulateETL_FinCharges, PopulateETL_FinPrePayments, COA lookup, IsTotalRow, ProcessPersonName |
| modErrorLog (246) | LogError, ClearSpecificError, Clear_Error_Tracking |
| Sheet*.cls | Worksheet_Change validators per ETL sheet (see 02) |

## Source dependencies (per module)

| Module | Needs |
|---|---|
| A Property | Property Matrix folder, every `*.xls*` directly inside, first sheet |
| B Property Sources | Compliance Workbook folder; `Property Control`!B3, sheet `Sources` col A |
| C Building | Compliance Workbook folder; sheet `Building Info` |
| D Unit Type / E Unit Type Charges | Compliance Workbooks (+ Property Matrix name lookup for D) |
| F Unit | Compliance Workbook Report; 50059 only: Rent Roll + SSN Extract |
| G Results & Reasons | Compliance Workbook folder; `Property Control`!B3, sheet `Results & Reasons` |
| H Resident | Rent Roll, All Active Resident report, CommUnit ETL file; 50059: ResResidents ETL + SSN Extraction |
| I Roommate | Rent Roll, All Active Resident report |
| J Lease Charges | Rent Roll, Property Code, Go Live Date, Lease Charge settings; 50059: SSN extract |
| K Security Deposit | Deposit on Hand report, Property Code, Go Live Date, deposit-type settings |
| L Charges & Prepayments | AR Aging report, Property Code, Go Live Date, COA Mapping |

## Export rule (ExportSheetToCSV and the per-module `Generate_*_CSV_Direct`)

Rows 1-2 (title + headers) and rows 3..last are copied to a new workbook and saved as `ETL_All_<Name>.xlsx`; an existing file is deleted first; nothing is
written when the last used row is below 3. The macro saves into the **parent** of the folder typed in the filter cell. The Angular tool deliberately
writes to the **folder the user selects** instead (requirement), keeping the file names: `ETL_All_CommProp`, `ETL_All_ResSourceNames`, `ETL_All_ResCancelReasons`,
`ETL_All_Aff_Building`, `ETL_All_ResUnitTypes`, `ETL_All_ResUnitTypeDetails`, `ETL_All_CommUnits`. Names for the remaining ETLs are confirmed when each is ported.
