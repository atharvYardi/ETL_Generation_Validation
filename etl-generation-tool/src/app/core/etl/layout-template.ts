import { InputFile } from '../models/etl.models';
import { LayoutMapping, ruleSheets, suggestLayout } from './layout-mapping';
import { SourceBook } from './source-book';

/**
 * A layout suggested from the Property Matrix and Compliance Workbooks uploaded on the Dashboard: the matrix headers the tool
 * recognises, the program columns it finds and the compliance program sheets that exist. Runs in the worker.
 */
export function suggestLayoutFromFiles(files: InputFile[]): LayoutMapping {
  const matrix: SourceBook[] = [];
  const compliance: SourceBook[] = [];
  for (const f of files) {
    try {
      if (f.role === 'matrix') matrix.push(SourceBook.fromBuffer(f.name, f.buffer, 'first'));
      else if (f.role === 'compliance') compliance.push(SourceBook.fromBuffer(f.name, f.buffer, ruleSheets(null)));
    } catch {
      /* an unreadable file simply adds no suggestions */
    }
  }
  return suggestLayout(matrix, compliance);
}
