import { ModuleDef, ModuleId, ModuleInputDef, ModuleOptionDef, SharedSource } from '../models/etl.models';

/** Optional Dashboard folder: the Property Matrix, used only to fill a blank Voyager Property Code (tool addition). */
const MATRIX_LOOKUP_INPUT: ModuleInputDef = {
  id: 'matrix',
  label: 'Property Matrix Folder (optional)',
  hint: 'Only used to look up a blank Voyager Property Code.',
  required: false,
  folder: true,
  shared: 'matrix',
};

/** Resident_Filter!E22 / Security Deposit!C11: the property of the report (tool: normally read from the file name). */
const PROPERTY_CODE_OPTION: ModuleOptionDef = {
  id: 'propertyCode',
  label: 'Property Code',
  hint: 'Only needed when one report is loaded and its file name does not start with the property code (e.g. b09).',
  type: 'text',
  required: false,
  placeholder: 'e.g. b09',
};

/** Catalogue of the twelve ETL modules (A-L). `status: 'planned'` = macro analysed, port not yet implemented. */
export const MODULES: ModuleDef[] = [
  {
    id: 'property',
    letter: 'A',
    title: 'Property',
    macroSource: 'Property.Populate_ETL_CommProp (Property Matrix folder)',
    outputs: ['ETL_CommProp'],
    outputFiles: ['ETL_All_CommProp'],
    mainFilterCell: 'AB2',
    status: 'ready',
    summary: 'Property Matrix workbooks to CommProperties: address, state codes, Affordable flag and Project_Type.',
    inputs: [
      { id: 'matrix', label: 'Property Matrix folder', hint: 'Every .xls/.xlsx/.xlsm directly inside the folder (first sheet of each).', required: true, folder: true, shared: 'matrix' },
      { id: 'compliance', label: 'Compliance Workbook folder (optional)', hint: 'When provided, the Property ETL is generated only for the properties of these workbooks.', required: false, folder: true, shared: 'compliance' },
    ],
  },
  {
    id: 'property-sources',
    letter: 'B',
    title: 'Property Sources',
    macroSource: 'Sources_Reasons.Populate_ETL_ResSourceNames (Compliance Workbook folder)',
    outputs: ['ETL_ResSourceNames'],
    outputFiles: ['ETL_All_ResSourceNames'],
    mainFilterCell: 'AB3',
    status: 'ready',
    summary: 'Sources sheet of each Compliance Workbook to ResSourceNames.',
    inputs: [
      { id: 'compliance', label: 'Compliance Workbook folder', hint: 'Needs "Property Control"!B3 and the "Sources" sheet.', required: true, folder: true, shared: 'compliance' },
      MATRIX_LOOKUP_INPUT,
    ],
  },
  {
    id: 'building',
    letter: 'C',
    title: 'Building',
    macroSource: 'Building.Populate_ETL_Aff_Building + Sheet5.Validate_Aff_Building',
    outputs: ['ETL_Aff_Building'],
    outputFiles: ['ETL_All_Aff_Building'],
    mainFilterCell: 'AB4',
    status: 'ready',
    summary: 'Building Info sheet of each Compliance Workbook to AffBuildings.',
    inputs: [{ id: 'compliance', label: 'Compliance Workbook folder', hint: '"Building Info" sheet.', required: true, folder: true, shared: 'compliance' }, MATRIX_LOOKUP_INPUT],
  },
  {
    id: 'unit-type',
    letter: 'D',
    title: 'Unit Type',
    macroSource: 'UnitType.Populate_ETL_ResUnitTypes (Compliance Workbook folder)',
    outputs: ['ETL_ResUnitTypes'],
    outputFiles: ['ETL_All_ResUnitTypes'],
    mainFilterCell: 'AB5',
    status: 'ready',
    summary: 'AMI & Unit Type Mapping sheet of each Compliance Workbook to ResUnitTypes (one row per Voyager Unit Type).',
    inputs: [
      { id: 'compliance', label: 'Compliance Workbook folder', hint: 'Needs "Property Control"!B3 and the "AMI & Unit Type Mapping" sheet.', required: true, folder: true, shared: 'compliance' },
      MATRIX_LOOKUP_INPUT,
    ],
  },
  {
    id: 'unit-type-charges',
    letter: 'E',
    title: 'Unit Type Charges',
    macroSource: 'UnitTypeCharges.Populate_ETL_ResUnitTypeDetails (Compliance Workbook folder)',
    outputs: ['ETL_ResUnitTypeDetails'],
    outputFiles: ['ETL_All_ResUnitTypeDetails'],
    mainFilterCell: 'AB6',
    status: 'ready',
    summary: 'Unit Type Charges sheet to ResUnitTypeDetails: every charge repeated for every unit type of the workbook.',
    inputs: [
      { id: 'compliance', label: 'Compliance Workbook folder', hint: 'Sheets "Unit Type Charges" and "AMI & Unit Type Mapping".', required: true, folder: true, shared: 'compliance' },
      MATRIX_LOOKUP_INPUT,
    ],
  },
  {
    id: 'unit',
    letter: 'F',
    title: 'Unit',
    macroSource: 'Unit.bas + Sheet18.Generate_ETL_AffUnits_Sheet (AffUnit_Filter)',
    outputs: ['ETL_CommUnits', 'ETL_AffUnits'],
    outputFiles: ['ETL_All_CommUnits', 'ETL_All_AffUnits'],
    mainFilterCell: 'AB7',
    status: 'ready',
    summary: 'CommUnits and AffUnits, both made from the Compliance Workbooks (AMI & Unit Type Mapping + Building Info).',
    objects: [
      { id: 'communits', label: 'CommUnits', sheet: 'ETL_CommUnits' },
      { id: 'affunits', label: 'AffUnits', sheet: 'ETL_AffUnits' },
    ],
    inputs: [
      { id: 'compliance', label: 'Compliance Workbook folder', hint: 'Sheets "AMI & Unit Type Mapping" and "Building Info" (CommUnits).', required: true, folder: true, shared: 'compliance' },
      MATRIX_LOOKUP_INPUT,
      { id: 'rentroll', label: 'Rent Roll Report', hint: 'Only for 50059 property (fills the AffUnits Alternate_Id). One per property; the property comes from the file name.', required: true, folder: false, when: ['affunits', '50059'] },
      { id: 'ssn', label: 'SSN Extract File', hint: 'Only for 50059 property (Alternate_Id and Contract_Number). One per property; the property comes from the file name.', required: true, folder: false, when: ['affunits', '50059'] },
    ],
  },
  {
    id: 'results-reasons',
    letter: 'G',
    title: 'Results & Reasons',
    macroSource: 'Sources_Reasons.Populate_ETL_ResCancelReasons (Compliance Workbook folder)',
    outputs: ['ETL_Rescancelreasons'],
    outputFiles: ['ETL_All_ResCancelReasons'],
    mainFilterCell: 'AB8',
    status: 'ready',
    summary: 'Results & Reasons sheet to Cancel Reasons with Contact, Unqualified, Cancel Application, Denial and Cancel Move-In flags.',
    inputs: [
      { id: 'compliance', label: 'Compliance Workbook folder', hint: 'Needs "Property Control"!B3 and the "Results & Reasons" sheet.', required: true, folder: true, shared: 'compliance' },
      MATRIX_LOOKUP_INPUT,
    ],
  },
  {
    id: 'resident',
    letter: 'H',
    title: 'Resident',
    macroSource: 'Resident.bas, Resident50059.bas, Sheet15 (ETL_ResTenants), Resident_Filter / 50059_Residents',
    outputs: ['ETL_ResTenants'],
    outputFiles: ['ETL_All_ResTenants'],
    status: 'ready',
    ready50059: true,
    summary: 'Rent Roll + Active Resident report to ResTenants (name split, address, SSN matching, key creation, 50059).',
    inputs: [
      { id: 'rentroll', label: 'Rent Roll Report', hint: 'One per property, e.g. "b09 country club apartments_community rent roll.xls". Unit code, tenant name, move-in and lease dates. The property comes from the file name.', required: true, folder: false, when: ['standard'] },
      { id: 'active', label: 'All Active Resident Report', hint: 'One per property, e.g. "b09 ..._allactiveresidents.xls". Middle name, SSN, e-mail and phone of the head of household.', required: true, folder: false, when: ['standard'] },
      { id: 'communit', label: 'CommUnit ETL File', hint: 'The CommUnits ETL file (ETL_All_CommUnits.xlsx, all properties). Address, city, state and zip are taken from it by Unit_Code + Property_Code.', required: false, folder: false, when: ['standard'] },
      { ...MATRIX_LOOKUP_INPUT, when: ['standard'] },
      { id: 'resresidents', label: 'ResResidents ETL File', hint: '50059 only: name and SSN matching.', required: true, folder: false, when: ['50059'] },
      { id: 'ssn', label: 'SSN Extraction File', hint: '50059 only.', required: true, folder: false, when: ['50059'] },
    ],
    options: [PROPERTY_CODE_OPTION],
  },
  {
    id: 'roommate',
    letter: 'I',
    title: 'Roommate',
    macroSource: 'Roommate.bas, Sheet20 (ETL_ResRoommates)',
    outputs: ['ETL_ResRoommates'],
    outputFiles: ['ETL_All_ResRoommates'],
    status: 'ready',
    summary: 'Household members (everyone except the head of household) from the All Active Resident report to ResRoommates.',
    inputs: [
      { id: 'active', label: 'All Active Resident Report', hint: 'One or more reports, e.g. "b09 country club apartments_allactiveresidents.xls". The property comes from the file name.', required: true, folder: false },
      MATRIX_LOOKUP_INPUT,
    ],
    options: [PROPERTY_CODE_OPTION],
  },
  {
    id: 'lease-charges',
    letter: 'J',
    title: 'Lease Charges',
    macroSource: 'LeaseCharges.bas (Lease Charges sheet)',
    outputs: ['ETL_ResLeaseCharges'],
    outputFiles: ['ETL_All_ResLeaseCharges'],
    status: 'ready',
    summary: 'Rent Roll charge columns (rent, subsidy) to ResLeaseCharges using the Lease Charge settings.',
    inputs: [
      { id: 'rentroll', label: 'Rent Roll Report', hint: 'One or more reports, e.g. "b09 country club apartments_community rent roll.xls". The property comes from the file name.', required: true, folder: false },
      { id: 'ssn', label: 'SSN Extract File (optional)', hint: 'Only for 50059 property: tenants listed as Head of household in its Pivot sheet only get the charges marked "Applicable for 50059".', required: false, folder: false, when: ['50059'] },
      MATRIX_LOOKUP_INPUT,
    ],
    options: [
      { id: 'goLiveDate', label: 'Go Live Date', hint: 'From_Date is the first day of its month (Lease Charges!C13).', type: 'date', required: true },
      PROPERTY_CODE_OPTION,
    ],
  },
  {
    id: 'security-deposit',
    letter: 'K',
    title: 'Security Deposit',
    macroSource: 'SecurityDeposit.bas (Security Deposit sheet)',
    outputs: ['ETL_FinDeposits'],
    outputFiles: ['ETL_All_FinDeposits'],
    status: 'ready',
    summary: 'Deposit on Hand report to FinDeposits using the deposit-type settings.',
    inputs: [
      { id: 'deposit', label: 'Deposit on Hand Report', hint: 'One or more reports, e.g. "b09 country club apartments_depositsonhand.xls". The property comes from the file name.', required: true, folder: false },
      MATRIX_LOOKUP_INPUT,
    ],
    options: [
      { id: 'goLiveDate', label: 'Go Live Date', hint: 'Post Month is the first day of the month before it (Security Deposit!C13).', type: 'date', required: true },
      { id: 'propertyCode', label: 'Property Code', hint: 'Security Deposit!C11. Only used when one report is loaded and its file name does not start with the property code.', type: 'text', required: false, placeholder: 'e.g. b09' },
      { id: 'excludedTypes', label: 'Deposit types to leave out', hint: 'Deposit types are taken from the report (Include = Yes) and their Charge Codes from the COA Mapping page. List types to set to No, separated by commas.', type: 'text', required: false, placeholder: 'e.g. Unapplied Deposit' },
    ],
  },
  {
    id: 'charges-prepayments',
    letter: 'L',
    title: 'Charges & Prepayments',
    macroSource: 'ChgPrepay.bas, COA Mapping',
    outputs: ['ETL_FinCharges', 'ETL_FinPrePayments'],
    outputFiles: ['ETL_All_FinCharges', 'ETL_All_FinPrePayments'],
    status: 'ready',
    summary: 'AR Aging to FinCharges and FinPrePayments using the COA Mapping.',
    inputs: [
      { id: 'aging', label: 'AR Aging Report', hint: 'One or more reports, e.g. "b09_country club apartments_aged receivable.xls". The property comes from the file name.', required: true, folder: false },
      MATRIX_LOOKUP_INPUT,
    ],
    options: [
      { id: 'goLiveDate', label: 'Go Live Date', hint: 'Charges are dated the day before it; Post Month is the first day of the month before it (ChgPrepay!C16).', type: 'date', required: true },
      PROPERTY_CODE_OPTION,
      { id: 'personPrefix', label: 'Person prefix (optional)', hint: 'Put in front of every PERSON / Ext_Ref_Person_Id (ChgPrepay!P17).', type: 'text', required: false, placeholder: 'leave blank if none' },
    ],
  },
];

/** Main_Filter "Select ETL Objects" list, in the order the sheet shows it. */
export const DASHBOARD_MODULE_IDS: ModuleId[] = ['property', 'property-sources', 'results-reasons', 'building', 'unit-type', 'unit-type-charges', 'unit'];

/** Order of the ETL types in the Populate Template drop-down. */
export const POPULATE_ORDER: ModuleId[] = [
  'property', 'property-sources', 'results-reasons', 'building', 'unit-type', 'unit-type-charges', 'unit',
  'resident', 'roommate', 'lease-charges', 'security-deposit', 'charges-prepayments',
];

/** The two Dashboard uploads (Main_Filter C8 and C13). */
export const SHARED_SOURCES: Record<SharedSource, ModuleInputDef> = {
  matrix: { id: 'matrix', label: 'Property Matrix Folder', hint: 'Every .xls/.xlsx/.xlsm directly inside the folder.', required: true, folder: true, shared: 'matrix' },
  compliance: { id: 'compliance', label: 'Compliance Workbook Folder', hint: 'Every .xls/.xlsx/.xlsm directly inside the folder.', required: true, folder: true, shared: 'compliance' },};

export function moduleById(id: string): ModuleDef | undefined {
  return MODULES.find((m) => m.id === id);
}

export const MODULE_IDS: ModuleId[] = MODULES.map((m) => m.id);
