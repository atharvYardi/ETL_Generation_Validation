import { cleanTrim, colLetterToIndex, findHeaderColumn, findHeaderRow } from '../../utils/excel-common';
import { readFilterPath, pathExists } from '../../utils/filter-path.helpers';
import {
  configContactResolveRow,
  configSheetHeader,
  resFindHeaderColumn,
  resFindHeaderRow,
  resolveContactLevelSheet,
} from '../../utils/resident-header.helpers';
import {
  normalizeUnitKey,
  parsePhoneByPrefix,
  sortTenantNameForDisplay,
  tenantMatchKey,
} from '../../utils/tenant-name.helpers';
import { WorksheetAdapter } from '../../utils/worksheet-adapter';
import { WorkbookRuntime } from '../workbook-runtime';
import { runBostonPostResidentValidation } from './resident-bostonpost.macro';
import { alignRealPageResidentRows } from './realpage-row-alignment.helpers';
import {
  applyResidentValidationFormulas,
  clearResidentValidation,
} from './resident-validation.helpers';

export { clearResidentValidation, applyResidentValidationFormulas } from './resident-validation.helpers';

const SHEET_RESIDENT = 'Resident';
const SHEET_FILTER = 'Filter';
const SHEET_CONFIG = 'Config';

type ContactPhones = [string, string, string, string];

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

export function clearResidentFilterData(runtime: WorkbookRuntime): void {
  const ws = runtime.getSheet(SHEET_FILTER);
  ws.setMergedRowValues(11, 'D', 'J', '');
  ws.setMergedRowValues(14, 'D', 'J', '');
  ws.setMergedRowValues(11, 'L', 'R', '');
}

export function runResidentValidation(runtime: WorkbookRuntime): void {
  if (runtime.platformId === 'bostonpost') {
    runBostonPostResidentValidation(runtime);
    return;
  }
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
      'Contact Level report path is missing or the file was not found.\nPhone and email in Source Data (columns N-Q) will be blank until a valid file path is set.',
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
    const sheets = wbAct.worksheets();
    wsActiveRes = sheets[0];
  }

  const wsConfig = runtime.getSheet(SHEET_CONFIG);
  const unitHeaderSrc = configSheetHeader(wsConfig, 'B3', 'C3');
  const tenantHeaderSrcRR = configSheetHeader(wsConfig, 'B4', 'C4');
  const moveinHeaderSrc = configSheetHeader(wsConfig, 'B5', 'C5');
  const unitHeaderSrcCR = configContactResolveRow(wsConfig, 7);
  const tenantHeaderfNameSrc = configContactResolveRow(wsConfig, 9);
  const tenantHeaderlNameSrc = configContactResolveRow(wsConfig, 10);
  const officeHeaderSrc = configContactResolveRow(wsConfig, 12);
  const homeHeaderSrc = configContactResolveRow(wsConfig, 13);
  const mobileHeaderSrc = configContactResolveRow(wsConfig, 14);
  const emailHeaderSrc = configContactResolveRow(wsConfig, 15);
  const statusHeaderSrc = configContactResolveRow(wsConfig, 17);

  if (hasActiveRes && runtime.fs) {
    const wbAct = runtime.fs.openWorkbook(activeResPath);
    const resolved = resolveContactLevelSheet(
      wbAct.worksheets(),
      unitHeaderSrcCR,
      tenantHeaderfNameSrc,
      tenantHeaderlNameSrc,
    );
    if (resolved) {
      wsActiveRes = resolved;
    }
    wbAct.close();
  }

  const colUnit = resFindHeaderColumn(wsRentRoll, unitHeaderSrc);
  const colTenant = resFindHeaderColumn(wsRentRoll, tenantHeaderSrcRR);
  const colMoveIn = resFindHeaderColumn(wsRentRoll, moveinHeaderSrc);
  const colUnitStatus = resFindHeaderColumn(wsRentRoll, 'Unit/Lease Status');

  let colApt = 0;
  let colTenantFName = 0;
  let colTenantLName = 0;
  let colOffice = 0;
  let colHome = 0;
  let colMobile = 0;
  let colEmail = 0;
  let colLeaseOcc = 0;
  let headerRowAR = 0;

  if (hasActiveRes && wsActiveRes) {
    colApt = resFindHeaderColumn(wsActiveRes, unitHeaderSrcCR);
    colTenantFName = resFindHeaderColumn(wsActiveRes, tenantHeaderfNameSrc);
    colTenantLName = resFindHeaderColumn(wsActiveRes, tenantHeaderlNameSrc);
    colOffice = resFindHeaderColumn(wsActiveRes, officeHeaderSrc);
    colHome = resFindHeaderColumn(wsActiveRes, homeHeaderSrc);
    colMobile = resFindHeaderColumn(wsActiveRes, mobileHeaderSrc);
    colEmail = resFindHeaderColumn(wsActiveRes, emailHeaderSrc);
    if (statusHeaderSrc !== '') {
      colLeaseOcc = resFindHeaderColumn(wsActiveRes, statusHeaderSrc);
    }
    headerRowAR = resFindHeaderRow(wsActiveRes, unitHeaderSrcCR);
  }

  if (colUnit === 0) {
    runtime.userMessage("'Unit' column not found in Rent Roll Report.", 'critical');
    return;
  }
  if (colTenant === 0) {
    runtime.userMessage("'Tenant' column not found in Rent Roll Report.", 'critical');
    return;
  }
  const headerRowRR = resFindHeaderRow(wsRentRoll, unitHeaderSrc);
  if (headerRowRR === 0) {
    runtime.userMessage('Unit column header not found in Rent Roll.', 'critical');
    return;
  }

  if (hasActiveRes && wsActiveRes) {
    if (
      unitHeaderSrcCR === '' ||
      tenantHeaderfNameSrc === '' ||
      tenantHeaderlNameSrc === ''
    ) {
      runtime.userMessage(
        'Config sheet: put each Contact Level export header (e.g. Unit #, First Name) in column B or C for the unit / first / last rows (about rows 7-10).',
        'critical',
      );
      return;
    }
    if (colApt === 0 || colTenantFName === 0 || colTenantLName === 0) {
      runtime.userMessage(
        'Contact Level report has no column that exactly matches a Config header (trimmed, case-insensitive).',
        'critical',
      );
      return;
    }
    if (headerRowAR <= 0) {
      runtime.userMessage('Could not find the header row in the Contact Level report.', 'critical');
      return;
    }
  }

  const dictActive = new Map<string, ContactPhones>();

  if (hasActiveRes && wsActiveRes && headerRowAR > 0) {
    const lastRowAR = wsActiveRes.lastUsedRowInCol(colApt);
    for (let i = headerRowAR + 1; i <= lastRowAR; i++) {
      if (colLeaseOcc > 0) {
        const occ = String(wsActiveRes.get(i, colLeaseOcc) ?? '');
        if (!occ.toLowerCase().includes('current')) {
          continue;
        }
      }
      let unitVal = cleanTrim(wsActiveRes.get(i, colApt) ?? '');
      let fName = cleanTrim(wsActiveRes.get(i, colTenantFName) ?? '');
      let lName = cleanTrim(wsActiveRes.get(i, colTenantLName) ?? '');
      let tenantVal = cleanTrim(`${fName} ${lName}`);
      if (tenantVal === '') {
        tenantVal = fName || lName;
      }
      if (unitVal === '' || tenantVal === '') {
        continue;
      }
      unitVal = normalizeUnitKey(unitVal);
      const key = `${unitVal}|${tenantMatchKey(tenantVal)}`;
      if (dictActive.has(key)) {
        continue;
      }
      let officeVal = '';
      let homeVal = '';
      let mobileVal = '';
      if (colOffice > 0 && colHome > 0 && colMobile > 0 && colOffice === colHome && colOffice === colMobile) {
        const parsed = parsePhoneByPrefix(String(wsActiveRes.get(i, colOffice) ?? ''));
        officeVal = parsed.office;
        homeVal = parsed.home;
        mobileVal = parsed.mobile;
      } else {
        if (colOffice > 0) {
          officeVal = cleanTrim(wsActiveRes.get(i, colOffice) ?? '');
        }
        if (colHome > 0) {
          homeVal = cleanTrim(wsActiveRes.get(i, colHome) ?? '');
        }
        if (colMobile > 0) {
          mobileVal = cleanTrim(wsActiveRes.get(i, colMobile) ?? '');
        }
      }
      const emailVal = colEmail > 0 ? cleanTrim(wsActiveRes.get(i, colEmail) ?? '') : '';
      dictActive.set(key, [officeVal, homeVal, mobileVal, emailVal]);
    }
  }

  const lastRow = wsRentRoll.lastUsedRowInCol(colUnit);
  let destRow = 7;
  for (let i = headerRowRR + 1; i <= lastRow; i++) {
    const srcTenant = cleanTrim(wsRentRoll.get(i, colTenant) ?? '');
    let srcStatus = 'OCCUPIED';
    if (colUnitStatus > 0) {
      srcStatus = cleanTrim(wsRentRoll.get(i, colUnitStatus) ?? '');
    }
    const unitValRaw = cleanTrim(wsRentRoll.get(i, colUnit) ?? '');
    if (
      unitValRaw !== '' &&
      srcTenant !== '' &&
      !srcTenant.toUpperCase().includes('VACANT') &&
      (colUnitStatus <= 0 || srcStatus.toUpperCase().includes('OCCUPIED'))
    ) {
      wsVal.setCol(destRow, 'K', unitValRaw);
      wsVal.setCol(destRow, 'L', srcTenant);
      if (colMoveIn > 0) {
        wsVal.setCol(destRow, 'M', wsRentRoll.get(i, colMoveIn));
      }
      destRow += 1;
    }
  }

  const lastValRow = wsVal.lastUsedRowInCol(colLetterToIndex('K'));
  for (let i = 7; i <= lastValRow; i++) {
    const unitVal = normalizeUnitKey(cleanTrim(wsVal.getCol(i, 'K') ?? ''));
    const tenantVal = cleanTrim(wsVal.getCol(i, 'L') ?? '');
    if (unitVal === '' || tenantVal === '') {
      continue;
    }
    const lookupKey = `${unitVal}|${tenantMatchKey(tenantVal)}`;
    if (hasActiveRes && dictActive.has(lookupKey)) {
      const arrData = dictActive.get(lookupKey)!;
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

  const dictSource = new Set<string>();
  const lastSourceRow = wsVal.lastUsedRowInCol(colLetterToIndex('K'));
  for (let i = lastSourceRow; i >= 7; i--) {
    const unitVal = normalizeUnitKey(cleanTrim(wsVal.getCol(i, 'K') ?? ''));
    const tenantVal = cleanTrim(wsVal.getCol(i, 'L') ?? '');
    if (unitVal === '' || tenantVal === '') {
      continue;
    }
    const dupKey = `${unitVal}|${tenantMatchKey(tenantVal)}`;
    if (dictSource.has(dupKey)) {
      wsVal.deleteRow(i);
    } else {
      dictSource.add(dupKey);
    }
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

  // Source and Voyager side by side (sorted by unit), then the RealPage validation runs on that layout.
  alignRealPageResidentRows(wsVal);
  applyResidentValidationFormulas(runtime, wsVal, { sortSides: false });
  runtime.notify('Validation Complete!', 'info');
}
