/**
 * Result sheet layouts of Aff_Implementation_Validation_Tool_RealPage.xlsm.
 * Row 5 = section titles, row 6 = column headers, data from row 7.
 */
export type SheetSectionKind = 'validation' | 'source' | 'voyager';

/** Column letters inclusive. */
export interface SheetSection {
  title: string;
  kind: SheetSectionKind;
  startCol: string;
  endCol: string;
  /** Validation check columns that Excel shows with a green header (rest stay blue). */
  greenFrom?: string;
  greenTo?: string;
  /** Derived (computed) columns: shown in the grid but not editable. */
  readOnly?: boolean;
  /** Show a single spacer before this section instead of one per skipped sheet column. */
  compactGap?: boolean;
  /** Column letters in this section that need extra width (long text such as comments). */
  wideCols?: string[];
}

/** Stand-alone block (pivot / summary) that doesn't align with the main grid rows. */
export interface SheetTableRegion {
  title: string;
  startCol: string;
  endCol: string;
  headerRow: number;
  dataStartRow: number;
}

export interface ModuleSheetLayout {
  moduleId: string;
  sheetName: string;
  summaryRows?: { labelCol: string; startRow: number; count: number }[];
  /** Last column of the merged count box in rows 1-3 (Excel: Unit = E, others = D). */
  summaryValueEnd?: string;
  sections: SheetSection[];
  /** Column holding YES/NO (or TRUE/FALSE) overall result — used for matched/mismatched counts. */
  totalMatchCol?: string;
  extras?: SheetTableRegion[];
}

const SUMMARY = [{ labelCol: 'A', startRow: 1, count: 3 }];

export const REALPAGE_MODULE_SHEET_LAYOUTS: ModuleSheetLayout[] = [
  {
    moduleId: 'property',
    sheetName: 'Property',
    summaryRows: SUMMARY,
    totalMatchCol: 'H',
    sections: [
      { title: 'Validation', kind: 'validation', startCol: 'A', endCol: 'H', greenFrom: 'B', greenTo: 'G' },
      { title: 'Source Data', kind: 'source', startCol: 'J', endCol: 'O' },
      { title: 'Voyager Data', kind: 'voyager', startCol: 'Q', endCol: 'V' },
    ],
  },
  {
    moduleId: 'building',
    sheetName: 'Building',
    summaryRows: SUMMARY,
    totalMatchCol: 'AE',
    sections: [{ title: 'Validation', kind: 'validation', startCol: 'A', endCol: 'AF' }],
  },
  {
    moduleId: 'unit-type',
    sheetName: 'Unit Type',
    summaryRows: SUMMARY,
    sections: [
      { title: 'Validation', kind: 'validation', startCol: 'A', endCol: 'G', greenFrom: 'A', greenTo: 'F' },
      { title: 'Source Data', kind: 'source', startCol: 'I', endCol: 'N' },
      { title: 'Voyager Data', kind: 'voyager', startCol: 'P', endCol: 'U' },
    ],
  },
  {
    moduleId: 'unit',
    sheetName: 'Unit',
    summaryRows: SUMMARY,
    summaryValueEnd: 'E',
    totalMatchCol: 'J',
    sections: [
      { title: 'Validation', kind: 'validation', startCol: 'A', endCol: 'K', greenFrom: 'D', greenTo: 'J' },
      { title: 'Source Data', kind: 'source', startCol: 'M', endCol: 'T' },
      { title: 'Voyager Data', kind: 'voyager', startCol: 'V', endCol: 'AC' },
    ],
  },
  {
    moduleId: 'resident',
    sheetName: 'Resident',
    summaryRows: SUMMARY,
    totalMatchCol: 'H',
    sections: [
      { title: 'Validation', kind: 'validation', startCol: 'A', endCol: 'I', greenFrom: 'B', greenTo: 'G' },
      { title: 'Source Data', kind: 'source', startCol: 'K', endCol: 'Q' },
      { title: 'Voyager Data', kind: 'voyager', startCol: 'S', endCol: 'Y' },
    ],
  },
  {
    moduleId: 'roommate',
    sheetName: 'Roommate',
    summaryRows: SUMMARY,
    sections: [
      { title: 'Validation', kind: 'validation', startCol: 'A', endCol: 'F', greenFrom: 'B', greenTo: 'D' },
      { title: 'Source Data', kind: 'source', startCol: 'H', endCol: 'J' },
      { title: 'Voyager Data', kind: 'voyager', startCol: 'M', endCol: 'P' },
    ],
  },
  {
    moduleId: 'lease-charges',
    sheetName: 'Lease Charges',
    summaryRows: SUMMARY,
    totalMatchCol: 'F',
    sections: [
      { title: 'Validation', kind: 'validation', startCol: 'A', endCol: 'G', greenFrom: 'B', greenTo: 'E' },
      { title: 'Source Data', kind: 'source', startCol: 'I', endCol: 'L' },
      { title: 'Voyager Data', kind: 'voyager', startCol: 'N', endCol: 'Q' },
      {
        title: 'Rent & Subsidy Validation',
        kind: 'validation',
        startCol: 'AB',
        endCol: 'AG',
        readOnly: true,
        compactGap: true,
        wideCols: ['AG'],
      },
    ],
    extras: [
      { title: 'Charge code summary', startCol: 'S', endCol: 'W', headerRow: 5, dataStartRow: 6 },
    ],
  },
  {
    moduleId: 'security-deposit',
    sheetName: 'Security Deposit',
    summaryRows: SUMMARY,
    totalMatchCol: 'E',
    sections: [
      { title: 'Validation', kind: 'validation', startCol: 'A', endCol: 'F', greenFrom: 'C', greenTo: 'E' },
      { title: 'Source Data', kind: 'source', startCol: 'H', endCol: 'K' },
      { title: 'Voyager Data', kind: 'voyager', startCol: 'M', endCol: 'P' },
    ],
  },
  {
    moduleId: 'charge-prepay',
    sheetName: 'Charge & Prepay',
    summaryRows: SUMMARY,
    sections: [
      { title: 'Validation', kind: 'validation', startCol: 'A', endCol: 'F', greenFrom: 'C', greenTo: 'E' },
      { title: 'Source Data', kind: 'source', startCol: 'H', endCol: 'K' },
      { title: 'Voyager Data', kind: 'voyager', startCol: 'M', endCol: 'R' },
    ],
    extras: [
      { title: 'Source charge codes', startCol: 'T', endCol: 'U', headerRow: 5, dataStartRow: 6 },
      { title: 'Voyager charge codes', startCol: 'W', endCol: 'X', headerRow: 5, dataStartRow: 6 },
    ],
  },
];

export type HeaderRole = 'id' | 'check' | 'plain';

/** Header fill role of a column (Excel: light blue ids, green checks, pale blue the rest). */
export function headerRole(
  section: SheetSection,
  colIndex: number,
  letterToIndex: (letter: string) => number,
  headerText: string,
): HeaderRole {
  if (section.kind !== 'validation') {
    return 'plain';
  }
  if (headerText.trim().toLowerCase() === 'match') {
    return 'check';
  }
  if (!section.greenFrom || !section.greenTo) {
    return 'plain';
  }
  const from = letterToIndex(section.greenFrom);
  const to = letterToIndex(section.greenTo);
  if (colIndex < from) {
    return 'id';
  }
  return colIndex <= to ? 'check' : 'plain';
}

export function exportFileNameFor(layout: ModuleSheetLayout): string {
  return `${layout.sheetName.replace(/[^A-Za-z0-9]/g, '')}ValidationReport.xlsx`;
}
