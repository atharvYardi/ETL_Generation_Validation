/**
 * Field rules taken from the Worksheet_Change handlers of the ETL sheets (Sheet3, 4, 8, 9, 10, 12, 16, 19, 26)
 * and Sheet5.Validate_Aff_Building. `required` = "<col> is missing."; `maxLength` = "<col> exceeds max length of N."
 * ETL_ResTenants (Sheet15) and ETL_ResRoommates (Sheet20) rules are added when those modules are ported.
 */
export interface FieldRule {
  column: string;
  required?: boolean;
  maxLength?: number;
  /** Beds/Baths on ETL_ResUnitTypes: missing, then "must be an integer.". */
  integer?: boolean;
}

export interface SheetRules {
  sheet: string;
  /** Macro source of the rule, for traceability. */
  source: string;
  fields: FieldRule[];
  /** Column whose duplicates are flagged ("Duplicate UnitType_Code: X"). */
  uniqueColumn?: string;
}

export const SHEET_RULES: SheetRules[] = [
  { sheet: 'ETL_CommProp', source: 'Sheet16.Worksheet_Change', fields: [{ column: 'Property_Code', required: true, maxLength: 8 }] },
  {
    sheet: 'ETL_ResSourceNames',
    source: 'Sheet8.ValidateResSourceNames',
    fields: [
      { column: 'Property_Code', required: true, maxLength: 8 },
      { column: 'Source_Name', required: true, maxLength: 40 },
    ],
  },
  {
    sheet: 'ETL_Rescancelreasons',
    source: 'Sheet9.Worksheet_Change',
    fields: [
      { column: 'Property_Code', required: true, maxLength: 8 },
      { column: 'Reasons', required: true, maxLength: 30 },
    ],
  },
  {
    sheet: 'ETL_ResUnitTypes',
    source: 'Sheet10.Worksheet_Change',
    uniqueColumn: 'UnitType_Code',
    fields: [
      { column: 'Description', required: true },
      { column: 'Beds', required: true, integer: true },
      { column: 'Baths', required: true, integer: true },
      { column: 'SQFT', required: true },
      { column: 'Rent', required: true },
    ],
  },
  {
    sheet: 'ETL_ResUnitTypeDetails',
    source: 'Sheet12.Worksheet_Change',
    fields: [
      { column: 'UnitType_Code', required: true, maxLength: 8 },
      { column: 'ChargeType', required: true },
      { column: 'ChargeCode', required: true },
      { column: 'Amount', required: true },
    ],
  },
  {
    sheet: 'ETL_CommUnits',
    source: 'Sheet4.Worksheet_Change',
    fields: [
      { column: 'Property_Code', required: true, maxLength: 8 },
      { column: 'Unit_Code', required: true, maxLength: 8 },
      { column: 'Rental_Type', required: true },
      { column: 'Country', required: true },
      { column: 'Bldg_Code', required: true, maxLength: 10 },
      { column: 'Address_1', required: true },
      { column: 'City', required: true },
      { column: 'State', required: true },
      { column: 'Zip_Code', required: true },
      { column: 'BedRooms', required: true },
      { column: 'Unit_Type', required: true, maxLength: 8 },
    ],
  },
  {
    sheet: 'ETL_AffUnits',
    source: 'Sheet19.Worksheet_Change',
    fields: [
      { column: 'Property_Code', required: true, maxLength: 8 },
      { column: 'Unit_Code', required: true, maxLength: 8 },
      { column: 'BedRooms', required: true },
    ],
  },
  {
    sheet: 'ETL_ResLeaseCharges',
    source: 'Sheet26.Worksheet_Change',
    fields: [
      { column: 'Property_Code', required: true, maxLength: 8 },
      { column: 'Charge_Code', required: true },
      { column: 'From_Date', required: true },
      { column: 'Amount', required: true },
    ],
  },
  {
    sheet: 'ETL_FinDeposits',
    source: 'Sheet3.Worksheet_Change',
    fields: [
      { column: 'Property_Code', required: true, maxLength: 8 },
      { column: 'Tenant_Code', required: true },
      { column: 'Charge_Code', required: true },
      { column: 'Amount', required: true },
      { column: 'Post_Month', required: true },
      { column: 'Invoice_Date', required: true },
    ],
  },
];
