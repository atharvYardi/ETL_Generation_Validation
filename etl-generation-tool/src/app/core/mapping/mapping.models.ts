import { getTemplate } from '../etl/etl-template';

export interface MappingRow {
  source: string;
  target: string;
  /** Extra columns of the set (e.g. "Is Subsidy"). */
  flags: Record<string, string>;
}

export interface MappingFlagDef {
  key: string;
  label: string;
  options: string[];
}

export interface MappingSetDef {
  id: string;
  title: string;
  /** Workbook sheet/area the defaults come from. */
  origin: string;
  /** ETL sheet the targets belong to (target dropdown = its headers). Empty = free text targets. */
  etlSheet: string;
  sourceLabel: string;
  targetLabel: string;
  flags: MappingFlagDef[];
  /** Which side must be unique across rows. */
  unique: 'target' | 'source';
  /** Targets that must be mapped (required-field validation). */
  requiredTargets: string[];
  /** Source (and target) values that must be non-blank. */
  description: string;
  /** Fixed list of targets offered in the target drop-down, for sets without an ETL sheet (RealPage Security Deposit / ChgPrepay). */
  targets?: string[];
  defaults: MappingRow[];
}

const row = (source: string, target: string, flags: Record<string, string> = {}): MappingRow => ({ source, target, flags });

const YES_NO = ['Yes', 'No'];

/** Targets of the MRI BostonPost Roommate mapping: the fields the Roommate macro reads from the All Active Resident report by header name. */
export const ROOMMATE_TARGETS = [
  'Unit_Code',
  'Household Member Name',
  'Relationship',
  'Date of Birth',
  'Roommate_MoveIn',
  'Roommate_Email',
  'Roommate_SSN',
  'Phone Number',
];

/** Voyager Lease Charge fields (ETL_ResLeaseCharges) a Rent Roll column can be mapped to. */
export const LEASE_CHARGE_COLUMN_TARGETS = ['Ext_Ref_Tenant_Id', 'Charge_Code', 'Amount', 'From_Date', 'To_Date', 'Property_Code', 'Is_Hold', 'Is_Taxable'];

/**
 * Lease Charges column mapping (Rent Roll column -> Voyager Lease Charge field), the same screen as "Resident columns": the target
 * list is the ETL_ResLeaseCharges header row, a source column is saved, validated, exported/imported and reloaded like every other set.
 * A blank source means "derived by the macro" (shown as such in the preview), which is what every field is by default.
 * Used by both ETL sources (the RealPage list adds this same set).
 */
export const LEASE_CHARGES_COLUMNS_SET: MappingSetDef = {
  id: 'lease-charges-columns',
  title: 'Lease Charges columns',
  origin: 'Tool addition (Lease Charges sheet / ETL_ResLeaseCharges)',
  etlSheet: 'ETL_ResLeaseCharges',
  sourceLabel: 'Source Column',
  targetLabel: 'Voyager Column (ETL_ResLeaseCharges)',
  flags: [],
  unique: 'target',
  requiredTargets: [],
  description:
    'Rent Roll column to ResLeaseCharges (Voyager Lease Charge) field. The charge amount columns and charge codes are set in "Lease charge settings"; fields left without a source are derived by the macro (Ext_Ref_Tenant_Id from unit and tenant name, From_Date from the Go Live Date, Property_Code from the file name).',
  defaults: LEASE_CHARGE_COLUMN_TARGETS.map((t) => row('', t)),
};

/** Defaults are the values stored in the workbook's filter/settings sheets. */
export const MAPPING_SETS: MappingSetDef[] = [
  {
    id: 'resident-columns',
    title: 'Resident columns',
    origin: 'Resident_Filter!S5:T27 (Source Columns / Target Columns)',
    etlSheet: 'ETL_ResTenants',
    sourceLabel: 'Source Column',
    targetLabel: 'Voyager Column (ETL_ResTenants)',
    flags: [],
    unique: 'target',
    requiredTargets: ['Unit_Code', 'First_Name', 'Last_Name'],
    description: 'Report column to ResTenants column. One source column can feed several targets (Tenant Name to First_Name and Last_Name).',
    defaults: [
      row('Apt Nbr', 'Unit_Code'),
      row('', 'Status'),
      row('Tenant Name', 'First_Name'),
      row('Tenant Name', 'Last_Name'),
      row('', 'Ext_Ref_Tenant_Id'),
      row('Household Member Name', 'Middle_Name'),
      row('SSN', 'Social_Security_Number'),
      row('Address_1', 'Address1'),
      row('Address_2', 'Address2'),
      row('City', 'City'),
      row('State', 'State'),
      row('Zip_Code', 'Zipcode'),
      row('Email', 'Email'),
      row('Phone Number', 'Phone_Number_1'),
      row('Phone Number', 'Phone_Number_2'),
      row('Phone Number', 'Phone_Number_3'),
      row('Phone Number', 'Phone_Number_4'),
      row('MI/Vac Date', 'Move_In_Date'),
      row('', 'Lease_Sign_Date'),
      row('', 'Notice_Date'),
      row('Lease From', 'Lease_From_Date'),
      row('Lease Expire', 'Lease_To_Date'),
      row('', 'Move_Out_Date'),
    ],
  },
  {
    id: 'resident-keys',
    title: 'Resident match key',
    origin: 'Resident_Filter!N12:P14 (Column names to prepare key)',
    etlSheet: '',
    sourceLabel: 'Rent Roll column',
    targetLabel: 'All Active Resident column',
    flags: [],
    unique: 'target',
    requiredTargets: [],
    description: 'Columns used to build the key that joins the Rent Roll to the All Active Resident report.',
    defaults: [row('Unit Code', 'Apt#'), row('Resident Name', 'Household Member Name')],
  },
  {
    id: 'roommate-columns',
    title: 'Roommate columns',
    origin: 'Tool addition (the macro reads these from fixed header names)',
    etlSheet: '',
    sourceLabel: 'All Active Resident column',
    targetLabel: 'Voyager Column (ETL_ResRoommates)',
    flags: [],
    unique: 'target',
    requiredTargets: [],
    targets: ROOMMATE_TARGETS,
    description:
      'For All Active Resident reports whose column names differ from the standard ones (Apt#, Household Member Name, Relation, Date of Birth, Move In, Email, Phone Number, SSN). A source column entered here is used for that Roommate field; a blank source keeps the standard header names, so the output does not change unless you fill a row in. If the report has no "Household Member Name" header, the header row is found from the source columns entered here.',
    defaults: ROOMMATE_TARGETS.map((t) => row('', t)),
  },
  {
    id: 'lease-charges',
    title: 'Lease charge settings',
    origin: "'Lease Charges'!O7:T10 (Lease Charge settings)",
    etlSheet: '',
    sourceLabel: 'Lease Charge Column Header',
    targetLabel: 'Charge Code',
    flags: [
      { key: 'subsidy', label: 'Is Subsidy charge code?', options: YES_NO },
      { key: 'for50059', label: 'Applicable for 50059 tenants?', options: YES_NO },
    ],
    unique: 'source',
    requiredTargets: [],
    description: 'Rent Roll charge columns and the Voyager charge code they post to.',
    defaults: [row('Rent', 'rent', { subsidy: 'No', for50059: 'No' }), row('Subsidy', 'sub', { subsidy: 'Yes', for50059: 'No' })],
  },
  LEASE_CHARGES_COLUMNS_SET,
  {
    id: 'security-deposit',
    title: 'Security deposit settings',
    origin: "'Security Deposit'!O7:R11",
    etlSheet: '',
    sourceLabel: 'Deposit Type',
    targetLabel: 'Charge Code',
    flags: [{ key: 'include', label: 'Include?', options: YES_NO }],
    unique: 'source',
    requiredTargets: [],
    description: 'Deposit types in the Deposit on Hand report and the charge code each posts to.',
    defaults: [
      row('Security Deposit', 'secdep', { include: 'Yes' }),
      row('Unapplied Deposit', '', { include: 'No' }),
      row('Pet Deposit', 'pet', { include: 'Yes' }),
    ],
  },
  {
    id: 'chgprepay-columns',
    title: 'Charges & Prepayments columns',
    origin: 'ChgPrepay!P8:Q12',
    etlSheet: '',
    sourceLabel: 'AR Aging column',
    targetLabel: 'Target',
    flags: [],
    unique: 'target',
    requiredTargets: ['Unit Code', 'Resident Name', 'Charge Code', 'Amount'],
    description: 'AR Aging Report columns used to build charges and prepayments.',
    defaults: [row('Apt Nbr', 'Unit Code'), row('Name', 'Resident Name'), row('Receivable Type', 'Charge Code'), row('Balance', 'Amount')],
  },
  // The COA Mapping lives on its own page (features/coa) with its own store (core/coa/coa.service.ts).
];

export function targetOptions(set: MappingSetDef): string[] {
  if (!set.etlSheet) return set.targets ?? [];
  return getTemplate(set.etlSheet).headers.filter((h) => h !== '');
}
