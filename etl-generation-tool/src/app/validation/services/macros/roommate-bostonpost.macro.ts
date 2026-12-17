/**
 * Boston Post roommate validation — All Active Residents (source) + Voyager Roommate Directory.
 */
import {
  cleanTrim,
  colLetterToIndex,
  findHeaderColumnDynamic,
  findHeaderColumnInRow,
  findHeaderRowDynamic,
} from '../../utils/excel-common';
import { readFilterPath, pathExists } from '../../utils/filter-path.helpers';
import {
  normalizeBostonPostUnitKey,
  normalizeTenantNameRR,
} from '../../utils/tenant-name.helpers';
import { WorksheetAdapter } from '../../utils/worksheet-adapter';
import { WorkbookRuntime } from '../workbook-runtime';
import { clearRoommateValidation } from './roommate-validation.helpers';
import {
  alignBostonPostRoommateSourceVoyager,
  applyBostonPostRoommateValidation,
  refreshRoommateMatchKeys,
} from './roommate-bostonpost-validation.helpers';

const SHEET_FILTER = 'Filter';
const SHEET_CONFIG = 'Config';
const SHEET_ROOMMATE = 'Roommate';

const ACTIVE_HEADER_SCAN_END = 35;
const VOYAGER_HEADER_SCAN_END = 15;

function getRoommateSourceColumn(
  voyagerColumn: string,
  wsConfig: WorksheetAdapter,
  wsSource: WorksheetAdapter,
  headerRow: number,
): number {
  const target = cleanTrim(voyagerColumn).toUpperCase();
  for (let row = 18; row <= 21; row++) {
    const voyLabel = cleanTrim(wsConfig.getCol(row, 'C') ?? '').toUpperCase();
    if (voyLabel === target) {
      const sourceHeader = cleanTrim(wsConfig.getCol(row, 'B') ?? '');
      const col = findHeaderColumnInRow(wsSource, headerRow, sourceHeader);
      if (col > 0) {
        return col;
      }
      return findHeaderColumnDynamic(
        wsSource,
        [sourceHeader, sourceHeader.replace(/-/g, ' '), sourceHeader.replace(/ /g, '')],
        headerRow,
        headerRow,
      );
    }
  }
  return 0;
}

function stripVoyagerResidentLabel(name: string): string {
  return cleanTrim(name.replace(/\s*\((Current|Past)\)\s*$/i, ''));
}

function voyagerPersonName(ws: WorksheetAdapter, row: number, colFirst: number, colMiddle: number, colLast: number): string {
  const parts: string[] = [];
  if (colFirst > 0) {
    parts.push(cleanTrim(ws.get(row, colFirst) ?? ''));
  }
  if (colMiddle > 0) {
    parts.push(cleanTrim(ws.get(row, colMiddle) ?? ''));
  }
  if (colLast > 0) {
    parts.push(cleanTrim(ws.get(row, colLast) ?? ''));
  }
  return cleanTrim(parts.filter(Boolean).join(' '));
}

function isRoommateDirectoryReport(ws: WorksheetAdapter): boolean {
  const title = cleanTrim(ws.get(1, 1) ?? '').toLowerCase();
  return title.includes('roommate directory');
}

function populateFromVoyagerRoommateDirectory(wsVoyager: WorksheetAdapter, wsRoommate: WorksheetAdapter): number {
  const headerRow = findHeaderRowDynamic(wsVoyager, ['Unit', 'First Name', 'Resident Name'], 1, VOYAGER_HEADER_SCAN_END);
  if (headerRow === 0) {
    return 0;
  }

  const colUnit = findHeaderColumnInRow(wsVoyager, headerRow, 'Unit');
  const colResidentName = findHeaderColumnInRow(wsVoyager, headerRow, 'Resident Name');
  const colFirst = findHeaderColumnInRow(wsVoyager, headerRow, 'First Name');
  const colMiddle = findHeaderColumnInRow(wsVoyager, headerRow, 'Middle Name');
  const colLast = findHeaderColumnInRow(wsVoyager, headerRow, 'Last Name');

  if (colUnit === 0 || colFirst === 0 || colLast === 0) {
    return 0;
  }

  let destRow = 7;
  let currentUnit = '';
  let currentHeadName = '';

  const lastRow = wsVoyager.lastUsedRowInCol(colUnit);
  for (let j = headerRow + 1; j <= lastRow; j++) {
    const unitRaw = cleanTrim(wsVoyager.get(j, colUnit) ?? '');
    if (unitRaw !== '') {
      currentUnit = unitRaw;
    }

    if (colResidentName > 0) {
      const resName = stripVoyagerResidentLabel(String(wsVoyager.get(j, colResidentName) ?? ''));
      if (resName !== '') {
        currentHeadName = resName;
      }
    }

    const first = cleanTrim(wsVoyager.get(j, colFirst) ?? '');
    if (first === '') {
      continue;
    }

    const fullRm = voyagerPersonName(wsVoyager, j, colFirst, colMiddle, colLast);
    if (fullRm === '' || currentUnit === '') {
      continue;
    }

    wsRoommate.setCol(destRow, 'N', currentUnit);
    wsRoommate.setCol(destRow, 'O', normalizeTenantNameRR(currentHeadName));
    wsRoommate.setCol(destRow, 'P', normalizeTenantNameRR(fullRm));
    destRow += 1;
  }

  return destRow - 7;
}

function populateFromLegacyVoyagerRoommate(wsVoyager: WorksheetAdapter, wsRoommate: WorksheetAdapter): number {
  const headerRowVoy = findHeaderRowDynamic(wsVoyager, ['Unit'], 1, VOYAGER_HEADER_SCAN_END);
  if (headerRowVoy === 0) {
    return 0;
  }

  const colVoyUnit = findHeaderColumnInRow(wsVoyager, headerRowVoy, 'Unit');
  const colVoyResident = findHeaderColumnInRow(wsVoyager, headerRowVoy, 'Resident');
  const colVoyRoommate = findHeaderColumnDynamic(
    wsVoyager,
    ['Roommate', 'First Name'],
    headerRowVoy,
    headerRowVoy,
  );

  if (colVoyUnit === 0 || colVoyResident === 0 || colVoyRoommate === 0) {
    return 0;
  }

  let destRow = 7;
  const lastRowVoy = wsVoyager.lastUsedRowInCol(colVoyRoommate);
  let currentUnit = '';
  let currentResident = '';
  for (let j = headerRowVoy + 1; j <= lastRowVoy; j++) {
    if (cleanTrim(wsVoyager.get(j, colVoyUnit) ?? '') !== '') {
      currentUnit = cleanTrim(wsVoyager.get(j, colVoyUnit) ?? '');
    }
    if (cleanTrim(wsVoyager.get(j, colVoyResident) ?? '') !== '') {
      currentResident = cleanTrim(wsVoyager.get(j, colVoyResident) ?? '');
    }
    const roommateName = cleanTrim(wsVoyager.get(j, colVoyRoommate) ?? '');
    if (roommateName !== '') {
      wsRoommate.setCol(destRow, 'N', currentUnit);
      wsRoommate.setCol(destRow, 'O', normalizeTenantNameRR(currentResident));
      wsRoommate.setCol(destRow, 'P', normalizeTenantNameRR(roommateName));
      destRow += 1;
    }
  }
  return destRow - 7;
}

export function runBostonPostRoommateValidation(runtime: WorkbookRuntime): void {
  const wsFilter = runtime.getSheet(SHEET_FILTER);
  const sourcePath = readFilterPath(runtime, wsFilter, 17, 'D');
  const voyagerPath = readFilterPath(runtime, wsFilter, 17, 'L');

  if (!pathExists(runtime, sourcePath)) {
    runtime.userMessage('All Active Residents source path is invalid.', 'critical');
    return;
  }
  if (!pathExists(runtime, voyagerPath)) {
    runtime.userMessage('Voyager Roommate Directory path is invalid.', 'critical');
    return;
  }
  if (!runtime.fs) {
    runtime.userMessage('Upload the All Active Residents and Voyager Roommate reports before running validation.', 'exclamation');
    return;
  }

  const wbSource = runtime.fs.openWorkbook(sourcePath);
  const wbVoyager = runtime.fs.openWorkbook(voyagerPath);
  const wsSource = wbSource.worksheets()[0];
  const wsVoyager = wbVoyager.worksheets()[0];
  const wsConfig = runtime.getSheet(SHEET_CONFIG);
  const wsRoommate = runtime.getSheet(SHEET_ROOMMATE);

  const unitHeaderForRow = cleanTrim(wsConfig.getCol(18, 'B') ?? 'Apt#');
  const headerRowSrc = findHeaderRowDynamic(
    wsSource,
    [unitHeaderForRow, 'Apt#', 'Unit'],
    1,
    ACTIVE_HEADER_SCAN_END,
  );

  const colUnit = getRoommateSourceColumn('Unit', wsConfig, wsSource, headerRowSrc);
  const colRoommate = getRoommateSourceColumn('Roommate', wsConfig, wsSource, headerRowSrc);
  let colMoveIn = getRoommateSourceColumn('Move_in', wsConfig, wsSource, headerRowSrc);
  if (colMoveIn === 0 && headerRowSrc > 0) {
    colMoveIn = findHeaderColumnDynamic(
      wsSource,
      ['Move-InDate', 'Move In Date', 'Move-In Date', 'Move In'],
      headerRowSrc,
      headerRowSrc,
    );
  }

  let colRelation = 0;
  const relationHeader = cleanTrim(wsConfig.getCol(23, 'B') ?? 'Relation');
  if (relationHeader !== '') {
    colRelation = findHeaderColumnInRow(wsSource, headerRowSrc, relationHeader);
    if (colRelation === 0) {
      colRelation = findHeaderColumnDynamic(wsSource, ['Relation'], headerRowSrc, headerRowSrc);
    }
  }

  if (headerRowSrc === 0) {
    runtime.userMessage('Source header row not found in All Active Residents report.', 'critical');
    wbSource.close();
    wbVoyager.close();
    return;
  }

  if (colUnit === 0 || colRoommate === 0 || colRelation === 0) {
    runtime.userMessage('Required columns not found in All Active Residents (Apt#, Household Member Name, Relation).', 'critical');
    wbSource.close();
    wbVoyager.close();
    return;
  }

  clearRoommateValidation(runtime, false);

  const lastRowSrc = wsSource.lastUsedRowInCol(colUnit);
  const dictUnitsHead = new Map<string, string>();
  const dictUnitsRoommates = new Map<string, Map<string, unknown>>();

  for (let i = headerRowSrc + 1; i <= lastRowSrc; i++) {
    const unitVal = normalizeBostonPostUnitKey(wsSource.get(i, colUnit));
    const memberName = cleanTrim(wsSource.get(i, colRoommate) ?? '');
    const relationVal = cleanTrim(wsSource.get(i, colRelation) ?? '');
    const moveInVal = colMoveIn > 0 ? wsSource.get(i, colMoveIn) : null;

    if (unitVal !== '' && memberName !== '' && relationVal !== '') {
      if (!dictUnitsRoommates.has(unitVal)) {
        dictUnitsRoommates.set(unitVal, new Map());
        dictUnitsHead.set(unitVal, '');
      }
      if (relationVal.toUpperCase().includes('HEAD')) {
        dictUnitsHead.set(unitVal, memberName);
      } else {
        dictUnitsRoommates.get(unitVal)!.set(memberName, moveInVal);
      }
    }
  }

  let destRow = 7;
  for (const unitKey of dictUnitsHead.keys()) {
    const headName = dictUnitsHead.get(unitKey) ?? '';
    const roommates = dictUnitsRoommates.get(unitKey)!;
    if (headName !== '' && roommates.size > 0) {
      for (const rmName of roommates.keys()) {
        wsRoommate.setCol(destRow, 'H', unitKey);
        wsRoommate.setCol(destRow, 'I', normalizeTenantNameRR(headName));
        wsRoommate.setCol(destRow, 'J', normalizeTenantNameRR(rmName));
        destRow += 1;
      }
    }
  }

  const voyBanner = cleanTrim(wsVoyager.get(2, 1) ?? '').replace(/^property=/i, '');
  wsRoommate.setCol(1, 'B', voyBanner);

  let voyRows = 0;
  if (isRoommateDirectoryReport(wsVoyager)) {
    voyRows = populateFromVoyagerRoommateDirectory(wsVoyager, wsRoommate);
  }
  if (voyRows === 0) {
    voyRows = populateFromLegacyVoyagerRoommate(wsVoyager, wsRoommate);
  }
  if (voyRows === 0) {
    runtime.userMessage('Could not read Voyager Roommate Directory (expected Unit + First/Last Name or Roommate column).', 'critical');
    wbSource.close();
    wbVoyager.close();
    return;
  }

  alignBostonPostRoommateSourceVoyager(wsRoommate);

  const lastRowSource = wsRoommate.lastUsedRowInCol(colLetterToIndex('H'));
  const lastRowVoy = wsRoommate.lastUsedRowInCol(colLetterToIndex('N'));
  refreshRoommateMatchKeys(wsRoommate, lastRowSource, lastRowVoy);

  wbSource.close();
  wbVoyager.close();

  applyBostonPostRoommateValidation(runtime, wsRoommate, lastRowSource, lastRowVoy);
  runtime.notify('Roommate Validation populated successfully.', 'info');
}
