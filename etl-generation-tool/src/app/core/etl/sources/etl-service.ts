import { EtlModuleResult, ModuleId, RunOptions } from '../../models/etl.models';
import { BuildContext } from '../property-lookup';
import { SourceBook } from '../source-book';
import { EtlSource } from './etl-source';

/** One module's generator: workbooks in, ETL tables + issues + run log out (the macro's `Generate_ETL_*` / `Pull_*` procedure). */
export type EtlBuilder = (books: SourceBook[], ctx: BuildContext) => EtlModuleResult;

/**
 * Strategy interface. One implementation per ETL source; the factory picks the one that runs.
 * Implementations must not call each other, so a change to one source cannot change the other.
 */
export interface EtlService {
  readonly source: EtlSource;
  /** Generator of a module for the given run options, or undefined when the module is not ported for this source. */
  builderFor(id: ModuleId, options?: RunOptions): EtlBuilder | undefined;
  /** True when the module can be generated for this source. */
  isImplemented(id: ModuleId, options?: RunOptions): boolean;
}
