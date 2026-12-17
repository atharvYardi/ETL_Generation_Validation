const EXT = /\.(xlsx|xls|xlsm|csv)$/i;

export type MatrixComplianceKind = 'matrix' | 'compliance' | 'unknown';

/** One workbook lists many properties (e.g. CONAM Property Matrix.xlsx). */
export function isSharedPortfolioMatrixFile(fileName: string): boolean {
  const n = fileName.toLowerCase();
  if (classifyMatrixComplianceFile(fileName) !== 'matrix' && !n.includes('matrix')) {
    return false;
  }
  if (
    n.includes('conam') ||
    n.includes('portfolio') ||
    n.includes('master matrix') ||
    n.includes('all properties') ||
    n.includes('property matrix')
  ) {
    return true;
  }
  const token = extractPropertyCodeFromFileName(fileName).toLowerCase();
  return GENERIC_FILE_TOKENS.has(token);
}

export function shouldShareMatrixAcrossProperties(matrixFiles: File[]): boolean {
  if (matrixFiles.length === 0) {
    return false;
  }
  if (matrixFiles.length === 1) {
    return true;
  }
  return matrixFiles.every((f) => isSharedPortfolioMatrixFile(f.name));
}

export function classifyMatrixComplianceFile(fileName: string): MatrixComplianceKind {
  const n = fileName.toLowerCase();
  if (n.includes('matrix') || n.includes('prop_matrix') || n.includes('propertymatrix')) {
    return 'matrix';
  }
  if (n.includes('compliance') || n.includes('compl') || n.includes('workbook')) {
    return 'compliance';
  }
  return 'unknown';
}

const GENERIC_FILE_TOKENS = new Set([
  'property',
  'matrix',
  'prop',
  'propmatrix',
  'compliance',
  'workbook',
  'export',
  'report',
  'data',
  'validation',
  'affordable',
  'implementation',
]);

/** Best-effort property code from filename (skips generic words; prefers Voyager-style codes like b09). */
export function extractPropertyCodeFromFileName(fileName: string): string {
  const base = fileName.replace(EXT, '').trim();
  const tokens = base.split(/[_\-.\s]+/).filter(Boolean);

  for (const token of tokens) {
    const lower = token.toLowerCase();
    if (GENERIC_FILE_TOKENS.has(lower)) {
      continue;
    }
    if (/^[A-Za-z]\d{2,5}$/.test(token)) {
      return token;
    }
  }

  for (const token of tokens) {
    const lower = token.toLowerCase();
    if (GENERIC_FILE_TOKENS.has(lower)) {
      continue;
    }
    if (/^[A-Za-z0-9]{2,24}$/.test(token)) {
      return token;
    }
  }

  const lead = base.match(/\b([A-Za-z]\d{2,5})\b/);
  if (lead) {
    return lead[1];
  }

  const parts = base.split(/[_\-.]+/).filter(Boolean);
  if (parts.length > 1) {
    const first = parts[0];
    if (/^[A-Za-z0-9]{2,24}$/.test(first) && !GENERIC_FILE_TOKENS.has(first.toLowerCase())) {
      return first;
    }
  }

  const leadAlpha = base.match(/^([A-Za-z0-9]{2,24})/);
  if (leadAlpha && !GENERIC_FILE_TOKENS.has(leadAlpha[1].toLowerCase())) {
    return leadAlpha[1];
  }

  return base.slice(0, 24) || 'Property';
}

export async function groupFilesByResolvedPropertyCode(
  files: File[],
  resolveCode: (file: File) => Promise<string>,
): Promise<Map<string, { code: string; files: File[] }>> {
  const map = new Map<string, { code: string; files: File[] }>();
  for (const file of files) {
    if (!EXT.test(file.name)) {
      continue;
    }
    const code = (await resolveCode(file)).trim() || extractPropertyCodeFromFileName(file.name);
    const key = code.toLowerCase();
    let entry = map.get(key);
    if (!entry) {
      entry = { code, files: [] };
      map.set(key, entry);
    }
    entry.files.push(file);
  }
  return map;
}

export interface WorkbookIdentityGroup {
  matchKey: string;
  voyagerCode: string;
  displayName: string;
  files: File[];
}

export async function groupFilesByWorkbookIdentity(
  files: File[],
  resolveIdentity: (file: File) => Promise<{
    matchKey: string;
    voyagerCode: string;
    displayName: string;
  }>,
): Promise<Map<string, WorkbookIdentityGroup>> {
  const map = new Map<string, WorkbookIdentityGroup>();
  for (const file of files) {
    if (!EXT.test(file.name)) {
      continue;
    }
    const identity = await resolveIdentity(file);
    const key = identity.matchKey || identity.voyagerCode.toLowerCase();
    let entry = map.get(key);
    if (!entry) {
      entry = {
        matchKey: key,
        voyagerCode: identity.voyagerCode,
        displayName: identity.displayName,
        files: [],
      };
      map.set(key, entry);
    } else {
      if (
        entry.displayName === entry.voyagerCode &&
        identity.displayName &&
        identity.displayName !== identity.voyagerCode
      ) {
        entry.displayName = identity.displayName;
      }
      if (!entry.voyagerCode && identity.voyagerCode) {
        entry.voyagerCode = identity.voyagerCode;
      }
    }
    entry.files.push(file);
  }
  return map;
}

export interface MatrixComplianceGroup {
  code: string;
  displayName: string;
  matrixFiles: File[];
  complianceFiles: File[];
  unknownFiles: File[];
}

export function groupMatrixComplianceFiles(files: File[]): MatrixComplianceGroup[] {
  const map = new Map<string, MatrixComplianceGroup>();

  for (const file of files) {
    if (!EXT.test(file.name)) {
      continue;
    }
    const code = extractPropertyCodeFromFileName(file.name);
    const key = code.toLowerCase();
    let group = map.get(key);
    if (!group) {
      group = {
        code,
        displayName: code,
        matrixFiles: [],
        complianceFiles: [],
        unknownFiles: [],
      };
      map.set(key, group);
    }
    const kind = classifyMatrixComplianceFile(file.name);
    if (kind === 'matrix') {
      group.matrixFiles.push(file);
    } else if (kind === 'compliance') {
      group.complianceFiles.push(file);
    } else {
      group.unknownFiles.push(file);
    }
  }

  return [...map.values()];
}

export function groupFilesByPropertyCode(files: File[]): Map<string, { code: string; files: File[] }> {
  const map = new Map<string, { code: string; files: File[] }>();
  for (const file of files) {
    if (!EXT.test(file.name)) {
      continue;
    }
    const code = extractPropertyCodeFromFileName(file.name);
    const key = code.toLowerCase();
    let entry = map.get(key);
    if (!entry) {
      entry = { code, files: [] };
      map.set(key, entry);
    }
    entry.files.push(file);
  }
  return map;
}
