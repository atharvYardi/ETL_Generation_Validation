/** Modules that support client-format export (additive; others show grid-only when data exists). */
export const CLIENT_VALIDATION_REPORT_MODULES = [
  'security-deposit',
  'lease-charges',
  'charge-prepay',
] as const;

export type ClientValidationReportModuleId = (typeof CLIENT_VALIDATION_REPORT_MODULES)[number];

export function supportsClientValidationExport(moduleId: string): moduleId is ClientValidationReportModuleId {
  return (CLIENT_VALIDATION_REPORT_MODULES as readonly string[]).includes(moduleId);
}

export type ClientValidationStatus = 'Pass' | 'Fail' | 'Partial';

export interface ClientValidationReportRow {
  /** Validation sheet row (primary source row for edits). */
  sourceSheetRow: number;
  /** Voyager block row on validation sheet, or 0 if not linked. */
  voyagerSheetRow: number;
  /** Lease Charges: sheet row for Rent amount (column L), when grouped. */
  rentSheetRow?: number;
  /** Lease Charges: sheet row for Subsidy amount (column L), when grouped. */
  subsidySheetRow?: number;
  /** Lease Charges: every source-block sheet row of this unit/resident. */
  sourceSheetRows?: number[];
  /** Lease Charges: every Voyager-block sheet row of the matched Voyager resident. */
  voyagerSheetRows?: number[];
  /** Lease Charges: Voyager-block row holding the RENT charge amount (0 = none). */
  voyagerRentRow?: number;
  /** Lease Charges: Voyager-block row holding the SUBRNT charge amount (0 = none). */
  voyagerSubsidyRow?: number;
  sourceUnit: string;
  voyagerUnit: string;
  personName: string;
  voyagerPersonName: string;
  voyagerTenantCode: string;
  validationStatus: ClientValidationStatus;
  comments: string;
  /** Security Deposit */
  balanceOnHand?: string;
  voyagerBalanceOnHand?: string;
  /** Lease Charges */
  rent?: string;
  voyagerRent?: string;
  subsidy?: string;
  voyagerSubsidyAmount?: string;
  /** Charge & Prepay */
  chargeLabel?: string;
  voyagerChargeLabel?: string;
  amount?: string;
  voyagerAmount?: string;
  /** Charge & Prepay: Voyager "Current" amount of the matched line (display only). */
  voyagerCurrentAmount?: string;
  /** Charge & Prepay: TRUE / FALSE results of the existing validation (display only). */
  tenantValidation?: string;
  chargeValidation?: string;
  amountValidation?: string;
}

export type ClientValidationEditableField =
  | 'sourceUnit'
  | 'voyagerUnit'
  | 'personName'
  | 'voyagerPersonName'
  | 'voyagerTenantCode'
  | 'balanceOnHand'
  | 'voyagerBalanceOnHand'
  | 'rent'
  | 'voyagerRent'
  | 'subsidy'
  | 'voyagerSubsidyAmount'
  | 'chargeLabel'
  | 'voyagerChargeLabel'
  | 'amount'
  | 'voyagerAmount'
  | 'voyagerCurrentAmount'
  | 'comments';

export type ClientReportColumnKey = keyof ClientValidationReportRow;

export interface ClientReportColumnDef {
  key: ClientReportColumnKey;
  label: string;
  edit: ClientValidationEditableField | null;
  align: 'left' | 'center';
}

const SEC_DEP_COLUMNS: readonly ClientReportColumnDef[] = [
  { key: 'sourceUnit', label: 'Source Unit', edit: 'sourceUnit', align: 'center' },
  { key: 'voyagerUnit', label: 'Voyager Unit', edit: 'voyagerUnit', align: 'center' },
  { key: 'personName', label: 'Person Name', edit: 'personName', align: 'left' },
  { key: 'voyagerPersonName', label: 'Voyager Person Name', edit: 'voyagerPersonName', align: 'left' },
  { key: 'voyagerTenantCode', label: 'Voyager Tenant Code', edit: 'voyagerTenantCode', align: 'center' },
  { key: 'balanceOnHand', label: 'Balance On Hand', edit: 'balanceOnHand', align: 'center' },
  {
    key: 'voyagerBalanceOnHand',
    label: 'Voyager Balance On Hand',
    edit: 'voyagerBalanceOnHand',
    align: 'center',
  },
  { key: 'validationStatus', label: 'Validation Status', edit: null, align: 'center' },
  { key: 'comments', label: 'Difference / Comments', edit: 'comments', align: 'left' },
];

const LEASE_CHARGE_COLUMNS: readonly ClientReportColumnDef[] = [
  { key: 'sourceUnit', label: 'Source Unit', edit: 'sourceUnit', align: 'center' },
  { key: 'voyagerUnit', label: 'Voyager Unit', edit: 'voyagerUnit', align: 'center' },
  { key: 'personName', label: 'Resident Name', edit: 'personName', align: 'left' },
  { key: 'voyagerPersonName', label: 'Voyager Resident Name', edit: 'voyagerPersonName', align: 'left' },
  { key: 'rent', label: 'Client Rent', edit: 'rent', align: 'center' },
  { key: 'voyagerRent', label: 'Voyager Rent', edit: 'voyagerRent', align: 'center' },
  { key: 'subsidy', label: 'Client Subsidy', edit: 'subsidy', align: 'center' },
  { key: 'voyagerSubsidyAmount', label: 'Voyager Subsidy Amount', edit: 'voyagerSubsidyAmount', align: 'center' },
  { key: 'validationStatus', label: 'Validation Status', edit: null, align: 'center' },
  { key: 'comments', label: 'Comments', edit: 'comments', align: 'left' },
];

/** Charge & Prepay: Apt Nbr, Voyager Tenant Name, Source Tenant Name, Tenant Validation, … Remarks. */
const CHARGE_PREPAY_COLUMNS: readonly ClientReportColumnDef[] = [
  { key: 'sourceUnit', label: 'Apt Nbr', edit: 'sourceUnit', align: 'center' },
  { key: 'voyagerPersonName', label: 'Voyager Tenant Name', edit: 'voyagerPersonName', align: 'left' },
  { key: 'personName', label: 'Source Tenant Name', edit: 'personName', align: 'left' },
  { key: 'tenantValidation', label: 'Tenant Validation', edit: null, align: 'center' },
  { key: 'chargeLabel', label: 'Receivable Type', edit: 'chargeLabel', align: 'left' },
  { key: 'voyagerChargeLabel', label: 'Voyager Charge Code', edit: 'voyagerChargeLabel', align: 'left' },
  { key: 'chargeValidation', label: 'Charge Code Validation', edit: null, align: 'center' },
  { key: 'amount', label: 'Source Amount', edit: 'amount', align: 'center' },
  { key: 'voyagerCurrentAmount', label: 'Voyager Current Amount', edit: 'voyagerCurrentAmount', align: 'center' },
  { key: 'amountValidation', label: 'Amount Validation', edit: null, align: 'center' },
  { key: 'comments', label: 'Remarks', edit: 'comments', align: 'left' },
];

export function clientReportColumnsForModule(moduleId: string): readonly ClientReportColumnDef[] {
  switch (moduleId) {
    case 'lease-charges':
      return LEASE_CHARGE_COLUMNS;
    case 'charge-prepay':
      return CHARGE_PREPAY_COLUMNS;
    case 'security-deposit':
    default:
      return SEC_DEP_COLUMNS;
  }
}
