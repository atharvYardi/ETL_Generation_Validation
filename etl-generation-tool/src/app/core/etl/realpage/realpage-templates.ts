import { EtlTemplateDef, ETL_TEMPLATES } from '../etl-templates.generated';

/**
 * "Aff Implementation Tool_RealPage.xlsm" has the same ETL sheets and headers as the MRI Boston Post workbook; only the
 * number format of a few row-3 cells differs (compared cell by cell when the workbook was analysed).
 * `null` = General (no entry in `formats`), '@' = Text (the value is written as typed, no number/date coercion).
 */
const FORMAT_OVERRIDES: Record<string, Record<string, string | null>> = {
  ETL_ResTenants: {
    Unit_Code: '@',
    Ext_Ref_Tenant_Id: '@',
    Phone_Number_2: '@',
    Phone_Number_4: '@',
    Move_Out_Date: '@',
  },
  ETL_ResRoommates: {
    Tenant_Code: null,
    Ext_Ref_Tenant_Id: '@',
    Roommate_PhoneNumber2: '@',
    Roommate_PhoneNumber4: '@',
  },
  ETL_ResLeaseCharges: {
    Tenant_Code: null,
    Property_Code: null,
  },
  ETL_FinDeposits: {
    Amount: '0.00',
    Property_Code: null,
    // the macro sets these NumberFormats on every row it writes (SecurityDeposit.bas)
    FromDate: 'mm/dd/yyyy',
    ToDate: 'mm/dd/yyyy',
    Post_Month: 'mm/dd/yyyy',
    Invoice_Date: 'mm/dd/yyyy',
  },
  ETL_ResUnitTypeDetails: {
    Amount: '0.00',
  },
};

const cache = new Map<string, EtlTemplateDef>();

/** The RealPage workbook's layout of an ETL sheet (the Boston template with the RealPage number formats applied). */
export function realPageTemplate(sheet: string): EtlTemplateDef {
  const key = sheet.toLowerCase();
  const hit = cache.get(key);
  if (hit) return hit;
  const base = ETL_TEMPLATES.find((x) => x.sheet.toLowerCase() === key);
  if (!base) throw new Error(`Unknown ETL template: ${sheet}`);
  const formats = { ...base.formats };
  for (const [header, fmt] of Object.entries(FORMAT_OVERRIDES[base.sheet] ?? {})) {
    if (fmt === null) delete formats[header];
    else formats[header] = fmt;
  }
  const t: EtlTemplateDef = { sheet: base.sheet, title: base.title, headers: [...base.headers], formats };
  cache.set(key, t);
  return t;
}
