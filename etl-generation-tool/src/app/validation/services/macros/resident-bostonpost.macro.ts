/**
 * Boston Post (MRI) Resident validation — mirrors Resident.bas in vba-modules-bostonpost.
 * Uses All Active Residents (Filter D14) with Config B6–B9 phone/email and B12–B13 unit/name.
 */
import {
  cleanTrim,
  colLetterToIndex,
  findHeaderColumn,
  findHeaderColumnDynamic,
  findHeaderRow,
} from '../../utils/excel-common';
import { readFilterPath, pathExists } from '../../utils/filter-path.helpers';
import {
  normalizeBostonPostUnitKey,
  parsePhoneByPrefix,
  normalizePersonNameForCompare,
  sortTenantNameForDisplay,
} from '../../utils/tenant-name.helpers';
import { WorksheetAdapter } from '../../utils/worksheet-adapter';
import { WorkbookRuntime } from '../workbook-runtime';
import { clearResidentValidation } from './resident-validation.helpers';
import {
  alignBostonPostResidentSourceVoyager,
  applyBostonPostResidentValidationFormulas,
} from './resident-bostonpost-validation.helpers';

const SHEET_RESIDENT = 'Resident';
const SHEET_FILTER = 'Filter';
const SHEET_CONFIG = 'Config';

/** All Active Residents headers (e.g. Apt#, Phone Number) often start around row 12. */
const ACTIVE_RES_HEADER_SCAN_END = 30;

const PHONE_NUMBER_HEADER_ALIASES = [
  'Phone Number',
  'Phone\nNumber',
  'Phone #',
  'Home Phone',
  'Phone',
];

type ContactPhones = [string, string, string, string];
type ActiveResEntry = { phones: ContactPhones; moveIn: unknown };

function findActiveResPhoneColumn(
  ws: WorksheetAdapter,
  officeHeaderSrc: string,
  homeHeaderSrc: string,
  mobileHeaderSrc: string,
): number {
  for (const h of [homeHeaderSrc, officeHeaderSrc, mobileHeaderSrc, ...PHONE_NUMBER_HEADER_ALIASES]) {
    if (cleanTrim(h) === '') {
      continue;
    }
    const col = findHeaderColumn(ws, h, 1, ACTIVE_RES_HEADER_SCAN_END);
    if (col > 0) {
      return col;
    }
  }
  return findHeaderColumnDynamic(ws, PHONE_NUMBER_HEADER_ALIASES, 1, ACTIVE_RES_HEADER_SCAN_END);
}

/**
 * MRI All Active Residents: one wrapped "Phone / Number" column holds the home phone.
 * Config maps the same header to Office/Home/Mobile for Voyager — use home (Source O) when only one column exists.
 */
function readActiveResPhoneFields(
  ws: WorksheetAdapter,
  row: number,
  colOffice: number,
  colHome: number,
  colMobile: number,
): { office: string; home: string; mobile: string } {
  const distinct = new Set([colOffice, colHome, colMobile].filter((c) => c > 0));
  if (distinct.size <= 1) {
    const col = colHome || colOffice || colMobile;
    if (col <= 0) {
      return { office: '', home: '', mobile: '' };
    }
    const raw = String(ws.get(row, col) ?? '');
    const parsed = parsePhoneByPrefix(raw);
    if (parsed.office !== '' || parsed.mobile !== '') {
      return parsed;
    }
    return { office: '', home: cleanTrim(raw), mobile: '' };
  }
  return {
    office: colOffice > 0 ? cleanTrim(ws.get(row, colOffice) ?? '') : '',
    home: colHome > 0 ? cleanTrim(ws.get(row, colHome) ?? '') : '',
    mobile: colMobile > 0 ? cleanTrim(ws.get(row, colMobile) ?? '') : '',
  };
}

function openWorkbookFirstSheet(runtime: WorkbookRuntime, filePath: string): WorksheetAdapter | null {
  if (!runtime.fs?.fileExists(filePath)) {
    return null;
  }
  const wb = runtime.fs.openWorkbook(filePath);
  const sheets = wb.worksheets();
  if (sheets.length === 0) {
    wb.close();
    return null;
  }
  return sheets[0];
}

export function runBostonPostResidentValidation(runtime: WorkbookRuntime): void {
  const wsFilter = runtime.getSheet(SHEET_FILTER);
  const rentrollPath = readFilterPath(runtime, wsFilter, 11, 'D');
  const activeResPath = readFilterPath(runtime, wsFilter, 14, 'D');
  const voyagerPath = readFilterPath(runtime, wsFilter, 11, 'L');

  if (!pathExists(runtime, rentrollPath)) {
    runtime.userMessage('Rent Roll Report path is invalid.', 'critical');
    return;
  }
  const hasActiveRes = activeResPath !== '' && pathExists(runtime, activeResPath);
  if (!pathExists(runtime, voyagerPath)) {
    runtime.userMessage('Voyager Resident Directory path is invalid.', 'critical');
    return;
  }
  if (!hasActiveRes) {
    runtime.userMessage(
      'All Active Residents report path is missing or the file was not found.\nPhone and email in Source Data (columns N-Q) will be blank until a valid file path is set.',
      'exclamation',
    );
  }

  const wsVal = runtime.getSheet(SHEET_RESIDENT);
  clearResidentValidation(runtime, false);

  const wsRentRoll = openWorkbookFirstSheet(runtime, rentrollPath);
  if (!wsRentRoll) {
    runtime.userMessage('Rent Roll Report path is invalid.', 'critical');
    return;
  }

  let wsActiveRes: WorksheetAdapter | undefined;
  if (hasActiveRes && runtime.fs) {
    const wbAct = runtime.fs.openWorkbook(activeResPath);
    wsActiveRes = wbAct.worksheets()[0];
  }

  const wsConfig = runtime.getSheet(SHEET_CONFIG);
  const unitHeaderSrc = cleanTrim(wsConfig.getCol(3, 'B') ?? '');
  const tenantHeaderSrc = cleanTrim(wsConfig.getCol(4, 'B') ?? '');
  const moveinHeaderSrc = cleanTrim(wsConfig.getCol(5, 'B') ?? '');
  const officeHeaderSrc = cleanTrim(wsConfig.getCol(6, 'B') ?? '');
  const homeHeaderSrc = cleanTrim(wsConfig.getCol(7, 'B') ?? '');
  const mobileHeaderSrc = cleanTrim(wsConfig.getCol(8, 'B') ?? '');
  const emailHeaderSrc = cleanTrim(wsConfig.getCol(9, 'B') ?? '');

  const colUnit = findHeaderColumn(wsRentRoll, unitHeaderSrc);
  const colTenant = findHeaderColumn(wsRentRoll, tenantHeaderSrc);
  let colMoveIn = findHeaderColumn(wsRentRoll, moveinHeaderSrc);
  if (colMoveIn === 0) {
    colMoveIn = findHeaderColumnDynamic(wsRentRoll, [
      'MI/Vac Date',
      'MI/VacDate',
      'Move In Date',
      'Move-In Date',
      moveinHeaderSrc,
    ]);
  }

  let colApt = 0;
  let colHHName = 0;
  let colOffice = 0;
  let colHome = 0;
  let colMobile = 0;
  let colEmail = 0;
  let colMoveInAR = 0;
  let headerRowAR = 0;

  if (hasActiveRes && wsActiveRes) {
    const aptHeaderSrc = cleanTrim(wsConfig.getCol(12, 'B') ?? '');
    const hhNameHeaderSrc = cleanTrim(wsConfig.getCol(13, 'B') ?? '');
    colApt = findHeaderColumn(wsActiveRes, aptHeaderSrc, 1, ACTIVE_RES_HEADER_SCAN_END);
    colHHName = findHeaderColumn(wsActiveRes, hhNameHeaderSrc, 1, ACTIVE_RES_HEADER_SCAN_END);
    colMoveInAR = findHeaderColumnDynamic(
      wsActiveRes,
      ['Move-In Date', 'Move In Date', 'Move-InDate', 'Move In'],
      1,
      ACTIVE_RES_HEADER_SCAN_END,
    );
    colOffice = findHeaderColumn(wsActiveRes, officeHeaderSrc, 1, ACTIVE_RES_HEADER_SCAN_END);
    colHome = findHeaderColumn(wsActiveRes, homeHeaderSrc, 1, ACTIVE_RES_HEADER_SCAN_END);
    colMobile = findHeaderColumn(wsActiveRes, mobileHeaderSrc, 1, ACTIVE_RES_HEADER_SCAN_END);
    const phoneCol = findActiveResPhoneColumn(wsActiveRes, officeHeaderSrc, homeHeaderSrc, mobileHeaderSrc);
    if (phoneCol > 0) {
      if (colOffice === 0) {
        colOffice = phoneCol;
      }
      if (colHome === 0) {
        colHome = phoneCol;
      }
      if (colMobile === 0) {
        colMobile = phoneCol;
      }
    }
    colEmail = findHeaderColumn(wsActiveRes, emailHeaderSrc, 1, ACTIVE_RES_HEADER_SCAN_END);
    headerRowAR = findHeaderRow(wsActiveRes, aptHeaderSrc, 1, ACTIVE_RES_HEADER_SCAN_END);
  }

  if (colUnit === 0) {
    runtime.userMessage("'Unit' column not found in Rent Roll Report.", 'critical');
    return;
  }
  if (colTenant === 0) {
    runtime.userMessage("'Tenant' column not found in Rent Roll Report.", 'critical');
    return;
  }
  const headerRowRR = findHeaderRow(wsRentRoll, unitHeaderSrc);
  if (headerRowRR === 0) {
    runtime.userMessage('Unit column header not found in Rent Roll.', 'critical');
    return;
  }

  if (hasActiveRes && wsActiveRes) {
    if (colApt === 0 || colHHName === 0) {
      runtime.userMessage('Apt# or Household Member Name not found in All Active Residents.', 'critical');
      return;
    }
    if (headerRowAR <= 0) {
      runtime.userMessage('Could not find the header row in the All Active Residents report.', 'critical');
      return;
    }
  }

  const dictActive = new Map<string, ActiveResEntry>();

  if (hasActiveRes && wsActiveRes && headerRowAR > 0) {
    const lastRowAR = wsActiveRes.lastUsedRowInCol(colApt);
    for (let i = headerRowAR + 1; i <= lastRowAR; i++) {
      const unitVal = normalizeBostonPostUnitKey(wsActiveRes.get(i, colApt));
      let tenantVal = cleanTrim(wsActiveRes.get(i, colHHName) ?? '');
      if (unitVal === '' || tenantVal === '') {
        continue;
      }
      const key = `${unitVal}|${normalizePersonNameForCompare(tenantVal)}`;
      if (dictActive.has(key)) {
        continue;
      }
      const moveInVal = colMoveInAR > 0 ? wsActiveRes.get(i, colMoveInAR) : null;
      const phones = readActiveResPhoneFields(wsActiveRes, i, colOffice, colHome, colMobile);
      const officeVal = phones.office;
      const homeVal = phones.home;
      const mobileVal = phones.mobile;
      const emailVal = colEmail > 0 ? cleanTrim(wsActiveRes.get(i, colEmail) ?? '') : '';
      dictActive.set(key, {
        phones: [officeVal, homeVal, mobileVal, emailVal],
        moveIn: moveInVal,
      });
    }
  }

  const lastRow = wsRentRoll.lastUsedRowInCol(colUnit);
  let destRow = 7;
  for (let i = headerRowRR + 1; i <= lastRow; i++) {
    const srcTenant = cleanTrim(wsRentRoll.get(i, colTenant) ?? '');
    const unitValRaw = cleanTrim(wsRentRoll.get(i, colUnit) ?? '');
    if (
      unitValRaw !== '' &&
      srcTenant !== '' &&
      !srcTenant.toUpperCase().includes('VACANT')
    ) {
      wsVal.setCol(destRow, 'K', unitValRaw);
      wsVal.setCol(destRow, 'L', srcTenant);
      let moveInCell: unknown = null;
      if (colMoveIn > 0) {
        moveInCell = wsRentRoll.get(i, colMoveIn);
      }
      if (cleanTrim(String(moveInCell ?? '')) === '' && hasActiveRes) {
        const lookupKey = `${normalizeBostonPostUnitKey(unitValRaw)}|${normalizePersonNameForCompare(srcTenant)}`;
        const active = dictActive.get(lookupKey);
        if (active?.moveIn != null && cleanTrim(String(active.moveIn ?? '')) !== '') {
          moveInCell = active.moveIn;
        }
      }
      if (cleanTrim(String(moveInCell ?? '')) !== '') {
        wsVal.setCol(destRow, 'M', moveInCell as string | number | boolean | Date);
      }
      destRow += 1;
    }
  }

  const lastValRow = wsVal.lastUsedRowInCol(colLetterToIndex('K'));
  for (let i = 7; i <= lastValRow; i++) {
    const unitVal = normalizeBostonPostUnitKey(wsVal.getCol(i, 'K'));
    const tenantVal = cleanTrim(wsVal.getCol(i, 'L') ?? '');
    if (unitVal === '' || tenantVal === '') {
      continue;
    }
    const lookupKey = `${unitVal}|${normalizePersonNameForCompare(tenantVal)}`;
    if (hasActiveRes && dictActive.has(lookupKey)) {
      const arrData = dictActive.get(lookupKey)!.phones;
      wsVal.setCol(i, 'N', arrData[0]);
      wsVal.setCol(i, 'O', arrData[1]);
      wsVal.setCol(i, 'P', arrData[2]);
      wsVal.setCol(i, 'Q', arrData[3]);
    }
  }

  const lastRowDisplay = wsVal.lastUsedRowInCol(colLetterToIndex('L'));
  for (let i = 7; i <= lastRowDisplay; i++) {
    wsVal.setCol(i, 'L', sortTenantNameForDisplay(wsVal.getCol(i, 'L')));
  }

  const wsVoyDir = openWorkbookFirstSheet(runtime, voyagerPath);
  if (!wsVoyDir) {
    runtime.userMessage('Voyager Resident Directory path is invalid.', 'critical');
    return;
  }

  wsVal.setCol(1, 'C', wsVoyDir.get(2, 1));

  const colUnitVoy = findHeaderColumn(wsVoyDir, 'Unit');
  const colTenantVoy = findHeaderColumn(wsVoyDir, 'Resident');
  const colMoveInVoy = findHeaderColumn(wsVoyDir, 'Move In');
  const colOfficeVoy = findHeaderColumn(wsVoyDir, 'Tel Num(Office)');
  const colHomeVoy = findHeaderColumn(wsVoyDir, 'Tel Num(Home)');
  const colMobileVoy = findHeaderColumn(wsVoyDir, 'Tel Num(Mobile)');
  const colEmailVoy = findHeaderColumn(wsVoyDir, 'Email');

  if (colUnitVoy === 0) {
    runtime.userMessage("'Unit' column not found in Voyager Directory.", 'critical');
    return;
  }
  if (colTenantVoy === 0) {
    runtime.userMessage("'Resident' column not found in Voyager Directory.", 'critical');
    return;
  }
  const headerRowVoyDir = findHeaderRow(wsVoyDir, 'Unit');
  if (headerRowVoyDir === 0) {
    runtime.userMessage('Unit column header not found in Voyager Directory.', 'critical');
    return;
  }

  const lastVoyRow = wsVoyDir.lastUsedRowInCol(colUnitVoy);
  destRow = 7;
  for (let i = headerRowVoyDir + 2; i <= lastVoyRow; i++) {
    if (
      cleanTrim(wsVoyDir.get(i, colUnitVoy) ?? '') !== '' &&
      cleanTrim(wsVoyDir.get(i, colTenantVoy) ?? '') !== ''
    ) {
      wsVal.setCol(destRow, 'S', wsVoyDir.get(i, colUnitVoy));
      wsVal.setCol(destRow, 'T', wsVoyDir.get(i, colTenantVoy));
      if (colMoveInVoy > 0) {
        wsVal.setCol(destRow, 'U', wsVoyDir.get(i, colMoveInVoy));
      }
      if (colOfficeVoy > 0) {
        wsVal.setCol(destRow, 'V', wsVoyDir.get(i, colOfficeVoy));
      }
      if (colHomeVoy > 0) {
        wsVal.setCol(destRow, 'W', wsVoyDir.get(i, colHomeVoy));
      }
      if (colMobileVoy > 0) {
        wsVal.setCol(destRow, 'X', wsVoyDir.get(i, colMobileVoy));
      }
      if (colEmailVoy > 0) {
        wsVal.setCol(destRow, 'Y', wsVoyDir.get(i, colEmailVoy));
      }
      destRow += 1;
    }
  }

  const lastRowT = wsVal.lastUsedRowInCol(colLetterToIndex('T'));
  for (let i = 7; i <= lastRowT; i++) {
    wsVal.setCol(i, 'T', sortTenantNameForDisplay(wsVal.getCol(i, 'T')));
  }

  alignBostonPostResidentSourceVoyager(wsVal);
  applyBostonPostResidentValidationFormulas(runtime, wsVal);
  runtime.notify('Validation Complete!', 'info');
}
