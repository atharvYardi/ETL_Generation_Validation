# 02 - Transformation rules, mappings and validations

Status legend: **Ported** = implemented and unit-tested in `etl-generation-tool`. **Analysed** = inventory only; rules still to be read from the VBA and ported.

## Shared helpers (Common.bas) - Ported (`core/etl/vba-helpers.ts`)

- `Trim` removes only ordinary spaces. `CleanTrim` removes Chr(160), CR, LF, then Trim.
- `AlphanumericOnly` keeps A-Z a-z 0-9.
- `FindHeaderRow/Column(ws, name, start=1, end=20)`: max last column over the rows, then row-major scan; match is case-insensitive and exact on `CleanTrim`'d text. ETL sheets use start row 2.
- `FindHeaderColumnSmartExact`: normalise (remove " " and "/", upper-case); matches the header text alone or joined with the cell below; merged cells use the merge anchor text.
- `FindHeaderRowSmart`: `Cells.Find` whole-cell, case-insensitive, no trimming, row by row.
- Excel write semantics: assigning a String to a General cell stores a number when it looks numeric (`assignLikeExcel`); "'" prefix or a Text column keeps text.

## A. Property - Ported (`modules/property.etl.ts`)

Input: every `*.xls*` in the Property Matrix folder (alphabetical), sheet 1.
1. Header map via SmartExact: Property_Code <- "Property Code"; Addr1 <- "Property Name/Description", else "Property Name"; Addr2 <- "Property Address 1"; City <- "Property City"; State <- "Property State"; ZipCode <- "Property ZIP".
2. Affordable headers (19): Project-Based Section 8 HUD/50059; Section 202 HUD/50059; Section 202 HUD/500592; Section 236; RAD PBV; RAD PBRA; RAD In Phase-In; RAD - Actively Converting; RAD - Reporting Agency; Low Income Housing Tax Credit; Tenant-Based Section 8 Vouchers; HOME; Rural Development; Rent Stabilized; SCRIE; DRIE; Bond; Local Program (List all local programs.); Local Programs - Reporting Requirements. None found: file skipped ("Affordable program headers missing in: file").
3. Any basic column missing (checked in the order Property_Code, Addr1, Addr2, City, State, ZipCode): file skipped ("Source column 'X' not found in: file"). Header row = first cell equal to "Property Code" (FindHeaderRowSmart); not found: skipped.
4. Rows: header row + 1 to last row of the Property Code column. Blank (Trim) property code: skipped.
5. Affordable = 1 if any affordable column is non-blank, else 0. Project_Type: "A" if any of the three HUD/202 columns non-blank, then "B" (Low Income Housing Tax Credit), "D" (HOME), "E" (Rural Development), comma-joined.
6. State: if Trim length > 2 and the case-sensitive full name is in the 50 states + DC + GU, MH, MP, PR, VI, AA, AP table, use the code; then upper-case.
7. Written: Property_Code, Country "US", Addr1, Addr2, City, State, ZipCode as text, Residential 1, Affordable, Project_Type. Error cell in a source row: macro stops (VBA type mismatch), rows so far are kept.

## B. Property Sources - Ported (`modules/sources-reasons.etl.ts`)

Per workbook: `Property Control`!B3 (Trim) blank -> skip; sheet `Sources` col A last row < 2 -> skip; each `CleanTrim`'d non-blank value from row 2 becomes
`[Property_Code, "", Source_Name, ""]`. Missing sheets skip the workbook silently (macro shows nothing); the run log reports them.

## G. Results & Reasons (Cancel Reasons, Contact Results, Unqualified Results) - Ported

Sheet `Results & Reasons`, header map from row 2 (`Trim`, case-sensitive, last duplicate wins). Required: Description, Contact Results, Unqualified Results, Cancel Application, Denials, Cancel MI (any missing: workbook skipped).
Rows 3..last row of col A; `Reasons = Trim(Description)` (the 30-character truncation in the macro is commented out, so none is applied); blank reason skipped; each of the five flags = -1 when `CleanTrim(cell) <> ""`, else empty, in order Contact_Results, Unqualified_Results, Cancel_Application, Denials, Cancel_Move_In.

## Mapping tables found in the workbook - Ported as defaults (`core/mapping/mapping.models.ts`)

| Set | Workbook range | Rows |
|---|---|---|
| Resident columns | Resident_Filter!S5:T27 | Apt Nbr>Unit_Code; Tenant Name>First_Name and Last_Name; Household Member Name>Middle_Name; SSN>Social_Security_Number; Address_1>Address1; Address_2>Address2; City; State; Zip_Code>Zipcode; Email; Phone Number>Phone_Number_1..4; MI/Vac Date>Move_In_Date; Lease From>Lease_From_Date; Lease Expire>Lease_To_Date; Status, Ext_Ref_Tenant_Id, Lease_Sign_Date, Notice_Date, Move_Out_Date have no source (derived) |
| Resident match key | Resident_Filter!N12:P14 | Unit Code>Apt#; Resident Name>Household Member Name |
| Lease charge settings | Lease Charges!O7:T10 | Rent>rent (not subsidy, not 50059); Subsidy>sub (subsidy, not 50059) |
| Security deposit settings | Security Deposit!O7:R11 | Security Deposit Yes secdep; Unapplied Deposit No; Pet Deposit Yes pet |
| Charges & Prepayments columns | ChgPrepay!P8:Q12 | Apt Nbr>Unit Code; Name>Resident Name; Receivable Type>Charge Code; Balance>Amount |
| COA Mapping | COA Mapping!B2:E | Source Charge Code>Voyager Charge Code; Is Subsidy; Is Suspense (Yes + No for Prepayment; blank is a Charge on FinCharges) |

Mapping validations: required target mapped, duplicate target (or source for value sets), unknown target (must be a column of the ETL sheet), blank source/target.
These mappings are stored and validated; the Resident, Lease, Deposit and Charges modules will consume them when ported.

## Validation rules from the sheet modules - Ported (`core/validation/validation-rules.ts`, `table-validator.ts`)

Each `Worksheet_Change` handler (rows >= 3) logs to Error_Tracking as `Sheet | Column | Row | message`.

| Sheet (code) | Required ("X is missing.") | Max length ("X exceeds max length of N.") |
|---|---|---|
| ETL_CommProp (Sheet16) | Property_Code | Property_Code 8 |
| ETL_ResSourceNames (Sheet8) | Property_Code, Source_Name | 8, Source_Name 40 |
| ETL_Rescancelreasons (Sheet9) | Property_Code, Reasons | 8, Reasons 30 |
| ETL_ResUnitTypes (Sheet10) | Description, Beds, Baths, SQFT, Rent; Beds/Baths integer ("must be an integer."); duplicate UnitType_Code ("Duplicate UnitType_Code: X") | - |
| ETL_ResUnitTypeDetails (Sheet12) | UnitType_Code, ChargeType, ChargeCode, Amount | UnitType_Code 8 |
| ETL_CommUnits (Sheet4) | Property_Code, Unit_Code, Rental_Type, Country, Bldg_Code, Address_1, City, State, Zip_Code, BedRooms, Unit_Type | 8, Unit_Code 8, Bldg_Code 10, Unit_Type 8 |
| ETL_AffUnits (Sheet19) | Property_Code, Unit_Code, BedRooms | 8, 8 |
| ETL_ResLeaseCharges (Sheet26) | Property_Code, Charge_Code, From_Date, Amount | 8 |
| ETL_FinDeposits (Sheet3) | Property_Code, Tenant_Code, Charge_Code, Amount, Post_Month, Invoice_Date | 8 |
| ETL_Aff_Building (Sheet5.Validate_Aff_Building) | Building_Code blank ("cannot be blank"), > 10 chars ("cannot exceed 10 characters"); BIN_Acquisition and BIN_Rehab both blank; Placed_In_Service_Date blank -> defaulted to 01/01/1900 and logged | - |
| ETL_ResTenants (Sheet15), ETL_ResRoommates (Sheet20) | Analysed, not ported (name processing, status, Ext_Ref_Tenant_Id, lease-date autofill, many required checks) | |

Rules are encoded for all sheets above and applied by the generic validator; they run for a sheet only when its module is ported. The Building rules are listed but not yet wired (module C pending).

## Not yet ported (inventory only)

C Building, D Unit Type, E Unit Type Charges, F Unit/AffUnits, H Resident (+50059), I Roommate, J Lease Charges, K Security Deposit, L Charges & Prepayments.
Procedure inventories are in doc 01. They total about 11,000 lines of VBA and must be read and ported module by module before parity can be claimed for them.
