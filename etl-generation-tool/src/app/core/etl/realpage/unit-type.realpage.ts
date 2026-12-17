import { EtlModuleResult } from '../../models/etl.models';
import { buildUnitTypes } from '../modules/unit-type.etl';
import { BuildContext } from '../property-lookup';
import { SourceBook } from '../source-book';
import { withMarketRentColumn } from './rent-column';

/** RealPage Unit Type: UnitType.bas is identical to the MRI BostonPost macro; only the Market Unit Rent column can be named in the settings. */
export function buildUnitTypesRealPage(books: SourceBook[], ctx: BuildContext): EtlModuleResult {
  const notes: string[] = [];
  const result = buildUnitTypes(withMarketRentColumn(books, ctx.options?.values?.['rentHeader'], notes), ctx);
  return { ...result, log: [...notes, ...result.log] };
}
