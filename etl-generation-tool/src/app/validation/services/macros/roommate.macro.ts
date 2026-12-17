import { cleanTrim, colLetterToIndex, findHeaderColumn, findHeaderRow } from '../../utils/excel-common';
import { readFilterPath, pathExists } from '../../utils/filter-path.helpers';
import { normalizeTenantNameRR } from '../../utils/tenant-name.helpers';
import {
  applyRoommateFormulas,
  clearRoommateValidation,
} from './roommate-validation.helpers';
import { WorksheetAdapter } from '../../utils/worksheet-adapter';
import { WorkbookRuntime } from '../workbook-runtime';
import { runBostonPostRoommateValidation } from './roommate-bostonpost.macro';
import { alignRealPageRoommateRows } from './realpage-row-alignment.helpers';

const SHEET_ROOMMATE = 'Roommate';
const SHEET_FILTER = 'Filter';
const SHEET_CONFIG = 'Config';

function formatMoveInKey(moveInVal: unknown): string {
  if (moveInVal instanceof Date) {
    const y = moveInVal.getFullYear();
    const m = String(moveInVal.getMonth() + 1).padStart(2, '0');
    const d = String(moveInVal.getDate()).padStart(2, '0');
    return `${y}${m}${d}`;
  }
  const s = cleanTrim(moveInVal);
  if (s === '') {
    return '';
  }
  const parsed = new Date(s);
  if (!Number.isNaN(parsed.getTime())) {
    const y = parsed.getFullYear();
    const m = String(parsed.getMonth() + 1).padStart(2, '0');
    const d = String(parsed.getDate()).padStart(2, '0');
    return `${y}${m}${d}`;
  }
  return s.replace(/\D/g, '').slice(0, 8);
}

export function clearRoommateFilterData(runtime: WorkbookRuntime): void {
  const ws = runtime.getSheet(SHEET_FILTER);
  ws.setMergedRowValues(17, 'D', 'J', '');
  ws.setMergedRowValues(17, 'L', 'R', '');
}

export { clearRoommateValidation } from './roommate-validation.helpers';

export function runRoommateValidation(runtime: WorkbookRuntime): void {
  if (runtime.platformId === 'bostonpost') {
    runBostonPostRoommateValidation(runtime);
    return;
  }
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
    runtime.userMessage('Upload the Contact Level and Voyager Roommate reports before running validation.', 'exclamation');
    return;
  }

  const wbSource = runtime.fs.openWorkbook(sourcePath);
  const wbVoyager = runtime.fs.openWorkbook(voyagerPath);
  const wsSource = wbSource.worksheets()[0];
  const wsVoyager = wbVoyager.worksheets()[0];
  const wsConfig = runtime.getSheet(SHEET_CONFIG);
  const wsRoommate = runtime.getSheet(SHEET_ROOMMATE);

  const colUnit = findHeaderColumn(wsSource, cleanTrim(wsConfig.getCol(8, 'B') ?? ''));
  const colFirstName = findHeaderColumn(wsSource, cleanTrim(wsConfig.getCol(9, 'B') ?? ''));
  const colLastName = findHeaderColumn(wsSource, cleanTrim(wsConfig.getCol(10, 'B') ?? ''));
  const colMoveIn = findHeaderColumn(wsSource, cleanTrim(wsConfig.getCol(11, 'B') ?? ''));
  const headerRowSrc = findHeaderRow(wsSource, cleanTrim(wsConfig.getCol(8, 'B') ?? ''));
  let colRelation = 0;
  if (cleanTrim(wsConfig.getCol(16, 'B') ?? '') !== '') {
    colRelation = findHeaderColumn(wsSource, cleanTrim(wsConfig.getCol(16, 'B') ?? ''));
  }
  const colStatus = findHeaderColumn(wsSource, cleanTrim(wsConfig.getCol(17, 'B') ?? ''));

  if (headerRowSrc === 0) {
    runtime.userMessage('Source header row not found.', 'critical');
    wbSource.close();
    wbVoyager.close();
    return;
  }
  if (colUnit === 0) {
    runtime.userMessage('Source column not found for: Unit', 'critical');
  }
  if (colFirstName === 0) {
    runtime.userMessage('Source column not found for: First Name', 'critical');
  }
  if (colLastName === 0) {
    runtime.userMessage('Source column not found for: Last Name', 'critical');
  }
  if (colMoveIn === 0) {
    runtime.userMessage('Source column not found for: Move_in', 'critical');
  }
  if (colRelation === 0) {
    runtime.userMessage('Source column not found for: Relation', 'critical');
  }
  if (colStatus === 0) {
    runtime.userMessage('Source column not found for: Status', 'critical');
  }

  clearRoommateValidation(runtime, false);

  const lastRowSrc = wsSource.lastUsedRowInCol(colUnit);
  const dictUnitsHead = new Map<string, string>();
  const dictUnitsRoommates = new Map<string, Map<string, unknown>>();

  for (let i = headerRowSrc + 1; i <= lastRowSrc; i++) {
    const unitVal = cleanTrim(wsSource.get(i, colUnit) ?? '');
    const firstName = cleanTrim(wsSource.get(i, colFirstName) ?? '');
    const lastName = cleanTrim(wsSource.get(i, colLastName) ?? '');
    const memberName = cleanTrim(`${firstName} ${lastName}`);
    const relationVal = cleanTrim(wsSource.get(i, colRelation) ?? '');
    const moveInVal = wsSource.get(i, colMoveIn);
    const statusVal = cleanTrim(wsSource.get(i, colStatus) ?? '');
    const householdKey = `${unitVal}|${formatMoveInKey(moveInVal)}`;

    if (
      unitVal !== '' &&
      memberName !== '' &&
      relationVal !== '' &&
      statusVal.toLowerCase() === 'current resident'
    ) {
      if (!dictUnitsRoommates.has(householdKey)) {
        dictUnitsRoommates.set(householdKey, new Map());
        dictUnitsHead.set(householdKey, '');
      }
      if (relationVal.toUpperCase() === 'HEAD OF HOUSEHOLD') {
        dictUnitsHead.set(householdKey, memberName);
      } else {
        dictUnitsRoommates.get(householdKey)!.set(memberName, moveInVal);
      }
    }
  }

  let destRow = 7;
  for (const unitKey of dictUnitsHead.keys()) {
    const headName = dictUnitsHead.get(unitKey) ?? '';
    const roommates = dictUnitsRoommates.get(unitKey)!;
    if (headName !== '' && roommates.size > 0) {
      for (const rmName of roommates.keys()) {
        wsRoommate.setCol(destRow, 'H', unitKey.split('|')[0]);
        wsRoommate.setCol(destRow, 'I', normalizeTenantNameRR(headName));
        wsRoommate.setCol(destRow, 'J', normalizeTenantNameRR(rmName));
        destRow += 1;
      }
    }
  }

  const lastRowSourceOut = wsRoommate.lastUsedRowInCol(colLetterToIndex('H'));
  if (lastRowSourceOut >= 7) {
    wsRoommate.sortRowsByColumn(7, lastRowSourceOut, colLetterToIndex('H'), 8, 10, true);
  }

  const voyBanner = cleanTrim(wsVoyager.get(2, 1) ?? '').replace(/^property=/i, '');
  wsRoommate.setCol(1, 'B', voyBanner);

  const headerRowVoy = findHeaderRow(wsVoyager, 'Unit');
  if (headerRowVoy === 0) {
    runtime.userMessage('Header row not found in Voyager Roommate Directory.', 'critical');
    wbSource.close();
    wbVoyager.close();
    return;
  }

  const colVoyUnit = findHeaderColumn(wsVoyager, 'Unit');
  const colVoyResident = findHeaderColumn(wsVoyager, 'Resident');
  const colVoyRoommate = findHeaderColumn(wsVoyager, 'Roommate');

  if (colVoyUnit === 0 || colVoyResident === 0 || colVoyRoommate === 0) {
    runtime.userMessage('Required Voyager columns not found.', 'critical');
    wbSource.close();
    wbVoyager.close();
    return;
  }

  destRow = 7;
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
      wsRoommate.setCol(destRow, 'O', currentResident);
      wsRoommate.setCol(destRow, 'P', roommateName);
      wsRoommate.setCol(destRow, 'M', `${currentUnit}${roommateName}`);
      destRow += 1;
    }
  }

  const lastRowVoyOut = wsRoommate.lastUsedRowInCol(colLetterToIndex('N'));
  if (lastRowVoyOut >= 7) {
    wsRoommate.sortRowsByColumn(7, lastRowVoyOut, colLetterToIndex('N'), 13, 16, true);
  }

  const lastRowSourceSorted = wsRoommate.lastUsedRowInCol(colLetterToIndex('H'));
  for (let rowA = 7; rowA <= lastRowSourceSorted; rowA++) {
    wsRoommate.setCol(
      rowA,
      'A',
      `${cleanTrim(wsRoommate.getCol(rowA, 'H') ?? '')}${cleanTrim(wsRoommate.getCol(rowA, 'J') ?? '')}`,
    );
  }

  wbSource.close();
  wbVoyager.close();

  // Source and Voyager side by side (sorted by unit), then the RealPage validation runs on that layout.
  alignRealPageRoommateRows(wsRoommate);
  const lastRowSource = wsRoommate.lastUsedRowInCol(colLetterToIndex('H'));
  const lastRowVoyAligned = wsRoommate.lastUsedRowInCol(colLetterToIndex('N'));

  applyRoommateFormulas(runtime, wsRoommate, lastRowSource, lastRowVoyAligned);
  runtime.notify('Roommate Validation populated successfully.', 'info');
}
