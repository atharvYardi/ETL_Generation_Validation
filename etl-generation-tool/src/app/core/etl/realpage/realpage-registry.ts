import { ModuleDef, ModuleId, ModuleInputDef, ModuleOptionDef } from '../../models/etl.models';
import { MODULES } from '../module-registry';
import { DEFAULT_ETL_SOURCE, EtlSource } from '../sources/etl-source';

/**
 * Module catalogue of "Aff Implementation Tool_RealPage.xlsm". The twelve modules, their letters and titles are the same as for
 * MRI BostonPost, so the navigation does not change; only the ones whose RealPage macro asks for different files or settings are
 * redefined here. Everything else is the MRI BostonPost definition itself (same object).
 */

const baseOf = (id: ModuleId): ModuleDef => MODULES.find((m) => m.id === id) as ModuleDef;
const input = (m: ModuleDef, inputId: string): ModuleInputDef => m.inputs.find((i) => i.id === inputId) as ModuleInputDef;
/** The optional Property Matrix lookup upload every report module has (same definition as MRI BostonPost). */
const MATRIX_LOOKUP_INPUT = input(baseOf('building'), 'matrix');
const optionOf = (m: ModuleDef, optionId: string): ModuleOptionDef => (m.options ?? []).find((o) => o.id === optionId) as ModuleOptionDef;

const PROPERTY_CODE_OPTION = (id: ModuleId): ModuleOptionDef => optionOf(baseOf(id), 'propertyCode') ?? {
  id: 'propertyCode',
  label: 'Property Code',
  hint: 'Only needed when one report is loaded and its file name does not start with the property code (e.g. b09).',
  type: 'text',
  required: false,
  placeholder: 'e.g. b09',
};

const GO_LIVE = (hint: string): ModuleOptionDef => ({ id: 'goLiveDate', label: 'Go Live Date', hint, type: 'date', required: true });

const RENT_ROLL_HEADER_OPTIONS = (when?: ModuleOptionDef['when']): ModuleOptionDef[] => [
  { id: 'unitHeader', label: 'Rent Roll Unit Header', hint: 'Header of the Unit column in the Rent Roll.', type: 'text', required: true, defaultValue: 'Bldg/Unit', placeholder: 'Bldg/Unit', when },
  { id: 'tenantHeader', label: 'Rent Roll Tenant Header', hint: 'Header of the Tenant name column in the Rent Roll.', type: 'text', required: true, defaultValue: 'Name', placeholder: 'Name', when },
];

/** Compliance Workbooks without a "Market Unit Rent" column (e.g. the AWI client's): the column read as the Market Unit Rent instead. */
const RENT_HEADER_OPTION: ModuleOptionDef = {
  id: 'rentHeader',
  label: 'Rent column when "Market Unit Rent" is missing',
  hint: 'Header on "AMI & Unit Type Mapping" read as the Market Unit Rent when the workbook has no "Market Unit Rent" column (for example Basic Unit Rent or Note Rent). Workbooks that have the column are not affected.',
  type: 'text',
  required: false,
  defaultValue: 'Basic Unit Rent',
  placeholder: 'Basic Unit Rent',
};

const REALPAGE_OVERRIDES: Partial<Record<ModuleId, ModuleDef>> = (() => {
  const unit = baseOf('unit');
  const unitType = baseOf('unit-type');
  const resident = baseOf('resident');
  const roommate = baseOf('roommate');
  const lease = baseOf('lease-charges');
  const deposit = baseOf('security-deposit');
  const charges = baseOf('charges-prepayments');
  return {
    unit: {
      ...unit,
      macroSource: 'Unit.bas + AffUnit50059.Generate_ETL_AffUnits_Sheet (AffUnit_Filter)',
      options: [RENT_HEADER_OPTION, ...RENT_ROLL_HEADER_OPTIONS(['affunits', '50059'])],
    },
    'unit-type': { ...unitType, options: [RENT_HEADER_OPTION] },
    resident: {
      ...resident,
      macroSource: 'Resident.bas, Resident50059.bas, Sheet15 (ETL_ResTenants), Resident_Filter / 50059_Residents',
      summary: 'Rent Roll + Contact Level Contact report to ResTenants (mapped columns, name split, lease dates, head-of-household match, CommUnit address, 50059).',
      inputs: [
        { ...input(resident, 'rentroll'), hint: 'One per property, e.g. "b09 ..._rent roll.xls". The columns named on the Source to Voyager Mapping page are copied; the property comes from the file name.' },
        { ...input(resident, 'active'), label: 'Contact Level Contact Report', hint: 'One per property. Matched to the Rent Roll by Unit + First Name + Last Name (head of household); gives Middle_Name, SSN, e-mail and phones.' },
        input(resident, 'communit'),
        { ...input(resident, 'matrix') },
        input(resident, 'resresidents'),
        input(resident, 'ssn'),
      ],
      options: [
        PROPERTY_CODE_OPTION('resident'),
        {
          id: 'statusFilterColumn',
          label: 'Rent Roll status column',
          hint: 'Only Rent Roll rows whose value in this column contains "Occupied" become residents (Resident_Filter!S29). Leave blank to take every row.',
          type: 'text',
          required: false,
          defaultValue: 'Unit/Lease Status',
          placeholder: 'Unit/Lease Status',
          when: ['standard'],
        },
      ],
    },
    roommate: {
      ...roommate,
      macroSource: 'Roommate.bas, Sheet20 (ETL_ResRoommates)',
      summary: 'Household members (everyone except the head of household) from the Contact Level Contact report to ResRoommates.',
      inputs: [{ ...input(roommate, 'active'), label: 'Contact Level Contact Report' }, MATRIX_LOOKUP_INPUT],
    },
    'lease-charges': {
      ...lease,
      macroSource: 'LeaseCharges.bas (Lease Charges sheet)',
      inputs: [
        input(lease, 'rentroll'),
        { id: 'ssn', label: 'SSN Extract File (optional)', hint: 'Only for 50059 property: tenants listed as Head of household in its Pivot sheet only get the charges marked "Applicable for 50059".', required: false, folder: false },
        MATRIX_LOOKUP_INPUT,
      ],
      options: [GO_LIVE('From_Date is the first day of its month (Lease Charges!C13).'), ...RENT_ROLL_HEADER_OPTIONS(), PROPERTY_CODE_OPTION('lease-charges')],
    },
    'security-deposit': {
      ...deposit,
      macroSource: 'SecurityDeposit.bas (Security Deposit sheet)',
      summary: 'Deposit on Hand report to FinDeposits using the Security deposit columns mapping and the three deposit Charge Codes.',
      options: [
        { id: 'postMonth', label: 'Post Month', hint: 'Post_Month of every deposit, as typed in Security Deposit!C13 (e.g. 1/1/2026).', type: 'text', required: true, placeholder: 'e.g. 1/1/2026' },
        { id: 'securityChargeCode', label: 'Security Deposit Charge Code', hint: 'Charge_Code of the Security Deposit Amount rows (Security Deposit!J11).', type: 'text', required: false, defaultValue: 'sdunit' },
        { id: 'petChargeCode', label: 'Pet Deposit Charge Code', hint: 'Charge_Code of the Pet Deposit Amount rows (Security Deposit!J12).', type: 'text', required: false },
        { id: 'otherChargeCode', label: 'Other Deposit Charge Code', hint: 'Charge_Code of the Other Deposit Amount rows (Security Deposit!J13).', type: 'text', required: false },
        PROPERTY_CODE_OPTION('security-deposit'),
      ],
    },
    'charges-prepayments': {
      ...charges,
      macroSource: 'ChgPrepay.bas, COA Mapping',
      options: [GO_LIVE('Charges are dated the day before it; Post Month is the first day of the month before it (ChgPrepay!C16).'), PROPERTY_CODE_OPTION('charges-prepayments')],
    },
  };
})();

/** The module definition for an ETL source (MRI BostonPost: the original definition, untouched). */
export function moduleFor(source: EtlSource | undefined, id: string): ModuleDef | undefined {
  const base = MODULES.find((m) => m.id === id);
  if (!base || (source ?? DEFAULT_ETL_SOURCE) !== 'realpage') return base;
  return REALPAGE_OVERRIDES[base.id] ?? base;
}

/** The twelve modules for an ETL source, in the same order as `MODULES`. */
export function modulesFor(source: EtlSource | undefined): ModuleDef[] {
  return MODULES.map((m) => moduleFor(source, m.id) as ModuleDef);
}
