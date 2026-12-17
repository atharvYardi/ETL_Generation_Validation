import { LEASE_CHARGES_COLUMNS_SET, MappingRow, MappingSetDef } from '../../mapping/mapping.models';

const row = (source: string, target: string, flags: Record<string, string> = {}): MappingRow => ({ source, target, flags });
const YES_NO = ['Yes', 'No'];

/** Fixed targets of the Security Deposit mapping (Security Deposit!Q5:Q17 of the RealPage workbook). */
export const SECURITY_DEPOSIT_TARGETS = [
  'DepositNumber',
  'Security Deposit Amount',
  'Pet Deposit Amount',
  'Other Deposit Amount',
  'FromDate',
  'ToDate',
  'Post_Month',
  'Invoice_Date',
  'Notes',
  'Company',
  'FundingEntity',
  'Resident Name',
  'Unit Code',
];

/** Fixed targets of the ChgPrepay mapping (ChgPrepay!Q9:Q13). */
export const CHGPREPAY_TARGETS = ['Unit Code', 'Resident Name', 'Charge Code', 'Charge Amount', 'Prepayment Amount'];

/**
 * Targets of the Roommate mapping: the ETL_ResRoommates columns that are read from the report, plus the three report columns the
 * macro finds by fixed names (Relationship, Household Name, Lease-level Occupancy Status).
 */
export const ROOMMATE_TARGETS = [
  'Unit_Code',
  'Roommate_FirstName',
  'Roommate_LastName',
  'Roommate_Email',
  'Roommate_MoveIn',
  'Roommate_SSN',
  'Roommate_PhoneNumber1',
  'Roommate_PhoneNumber2',
  'Roommate_PhoneNumber3',
  'Roommate_PhoneNumber4',
  'Relationship',
  'Household Name',
  'Occupancy Status',
];

/**
 * Mapping sets of "Aff Implementation Tool_RealPage.xlsm". Same set ids as the MRI BostonPost sets where the macro reads the same
 * kind of table, with the RealPage defaults (the values stored in the RealPage workbook's filter sheets). The two sources keep
 * separate stores (see MappingService), so editing one never changes the other.
 */
export const REALPAGE_MAPPING_SETS: MappingSetDef[] = [
  {
    id: 'resident-columns',
    title: 'Resident columns',
    origin: 'Resident_Filter!S5:T28 (Source Columns / Target Columns)',
    etlSheet: 'ETL_ResTenants',
    sourceLabel: 'Source Column',
    targetLabel: 'Voyager Column (ETL_ResTenants)',
    flags: [],
    unique: 'target',
    requiredTargets: ['Unit_Code', 'First_Name', 'Last_Name'],
    description:
      'Report column to ResTenants column. One source column can feed several targets (Name to First_Name and Last_Name). The Roommate ETL reads the Social_Security_Number, Email and Phone_Number_1-4 rows of this table too (Resident_Filter!S12, S18-S22).',
    defaults: [
      row('Bldg/Unit', 'Unit_Code'),
      row('', 'Status'),
      row('Name', 'First_Name'),
      row('Name', 'Last_Name'),
      row('', 'Ext_Ref_Tenant_Id'),
      row('Middle Name', 'Middle_Name'),
      row('', 'Social_Security_Number'),
      row('Address_1', 'Address1'),
      row('Address_2', 'Address2'),
      row('City', 'City'),
      row('State', 'State'),
      row('Zip_Code', 'Zipcode'),
      row('E-mail', 'Email'),
      row('', 'Phone_Number_1'),
      row('Home Phone', 'Phone_Number_2'),
      row('', 'Phone_Number_3'),
      row('Cell Phone', 'Phone_Number_4'),
      row('Move-In', 'Move_In_Date'),
      row('', 'Lease_Sign_Date'),
      row('', 'Notice_Date'),
      row('Lease Start', 'Lease_From_Date'),
      row('Lease End', 'Lease_To_Date'),
      row('Move-Out', 'Move_Out_Date'),
    ],
  },
  {
    id: 'resident-keys',
    title: 'Resident match key',
    origin: 'Resident_Filter!N12:Q14 (Column names to prepare key)',
    etlSheet: '',
    sourceLabel: 'Rent Roll column',
    targetLabel: 'Contact Level Contact Report column',
    flags: [],
    unique: 'target',
    requiredTargets: [],
    description:
      'Columns that join the Rent Roll to the Contact Level Contact Report: Unit (N14), First Name (P14) and Last Name (Q14). Only the Contact Level Contact Report column is read by the macro.',
    defaults: [row('Unit Code', 'Unit #'), row('First Name', 'First Name'), row('Last Name', 'Last Name')],
  },
  {
    id: 'roommate-columns',
    title: 'Roommate columns',
    origin: 'Tool addition (the macro reads these from Resident_Filter!S:T and fixed header names)',
    etlSheet: '',
    sourceLabel: 'Contact Level Contact report column',
    targetLabel: 'Voyager Column (ETL_ResRoommates)',
    flags: [],
    unique: 'target',
    requiredTargets: [],
    targets: ROOMMATE_TARGETS,
    description:
      'For reports whose column names differ from the standard ones (for example "Resident Activity" reports). A source column entered here is used for that Roommate field; a blank source keeps the standard behaviour (the Resident columns / Resident match key mappings and the usual header names). If the report has no "Household Member Name" or "Relationship" header, the header row is found from the source columns entered here.',
    defaults: ROOMMATE_TARGETS.map((t) => row('', t)),
  },
  {
    id: 'lease-charges',
    title: 'Lease charge settings',
    origin: "'Lease Charges'!O9:T20 (Lease Charge settings)",
    etlSheet: '',
    sourceLabel: 'Lease Charge Column Header',
    targetLabel: 'Charge Code',
    flags: [
      { key: 'subsidy', label: 'Is Subsidy charge code?', options: YES_NO },
      { key: 'for50059', label: 'Applicable for 50059 tenants?', options: YES_NO },
    ],
    unique: 'source',
    requiredTargets: [],
    description: 'Rent Roll charge columns and the Voyager charge code they post to (the macro reads up to 12 rows).',
    defaults: [row('Rent', 'rent', { subsidy: 'No', for50059: 'No' }), row('VOUCHERHOUSING', 'sub', { subsidy: 'Yes', for50059: 'No' })],
  },
  LEASE_CHARGES_COLUMNS_SET,
  {
    id: 'security-deposit',
    title: 'Security deposit columns',
    origin: "'Security Deposit'!P5:Q17 (Source Column / Target Column)",
    etlSheet: '',
    sourceLabel: 'Deposit on Hand report column',
    targetLabel: 'Target',
    flags: [],
    unique: 'target',
    requiredTargets: [],
    description:
      'Report column for each ETL_FinDeposits field. Each of Security / Pet / Other Deposit Amount that has a column name becomes its own deposit row when its amount is above 0. Deposit on Hand reports usually map Security to Deposit End Balance; Resident Deposit Audit (Totals by Resident) maps Security to Resident Balance on Hand (Ending Balance is also accepted). Pet/Other can map to Required Pet/Other Deposit when those balances are split. Resident Name and Unit Code fall back to "Resident HouseHold Name" / "Unit Number" when blank. Post_Month comes from the Post Month setting, not from the report.',
    targets: SECURITY_DEPOSIT_TARGETS,
    defaults: [
      row('', 'DepositNumber'),
      row('Deposit End Balance', 'Security Deposit Amount'),
      row('', 'Pet Deposit Amount'),
      row('', 'Other Deposit Amount'),
      row('', 'FromDate'),
      row('', 'ToDate'),
      row('', 'Post_Month'),
      row('Move In Date', 'Invoice_Date'),
      row('', 'Notes'),
      row('', 'Company'),
      row('', 'FundingEntity'),
      row('Resident HouseHold Name', 'Resident Name'),
      row('Unit Number', 'Unit Code'),
    ],
  },
  {
    id: 'chgprepay-columns',
    title: 'Charges & Prepayments columns',
    origin: 'ChgPrepay!P9:Q13',
    etlSheet: '',
    sourceLabel: 'AR Aging column',
    targetLabel: 'Target',
    flags: [],
    unique: 'target',
    requiredTargets: CHGPREPAY_TARGETS,
    description: 'AR Aging Report columns for the Unit, Resident, charge code, charge amount (FinCharges) and prepayment amount (FinPrePayments). All five must be found in one header row.',
    targets: CHGPREPAY_TARGETS,
    defaults: [
      row('Bldg/Unit', 'Unit Code'),
      row('Name', 'Resident Name'),
      row('Code Description', 'Charge Code'),
      row('Total Delinquent', 'Charge Amount'),
      row('Total Prepaid', 'Prepayment Amount'),
    ],
  },
];
