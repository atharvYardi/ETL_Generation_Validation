import { ModuleId, RunOptions } from '../../models/etl.models';
import { buildAffBuilding } from '../modules/building.etl';
import { buildChargesPrepay } from '../modules/charges-prepay.etl';
import { buildUnitModule } from '../modules/aff-units.etl';
import { buildLeaseCharges } from '../modules/lease-charges.etl';
import { buildCommProp } from '../modules/property.etl';
import { buildResidents } from '../modules/resident.etl';
import { buildResident50059 } from '../modules/resident50059.etl';
import { buildRoommates } from '../modules/roommate.etl';
import { buildFinDeposits } from '../modules/security-deposit.etl';
import { buildCancelReasons, buildSourceNames } from '../modules/sources-reasons.etl';
import { buildUnitTypeCharges } from '../modules/unit-type-charges.etl';
import { buildUnitTypes } from '../modules/unit-type.etl';
import { EtlBuilder, EtlService } from './etl-service';
import { EtlSource } from './etl-source';

const BUILDERS: Partial<Record<ModuleId, EtlBuilder>> = {
  property: buildCommProp,
  'property-sources': buildSourceNames,
  building: buildAffBuilding,
  'results-reasons': buildCancelReasons,
  'unit-type': buildUnitTypes,
  'unit-type-charges': buildUnitTypeCharges,
  unit: buildUnitModule, // CommUnits, plus AffUnits when it is ticked
  'security-deposit': buildFinDeposits,
  roommate: buildRoommates,
  'lease-charges': buildLeaseCharges,
  'charges-prepayments': buildChargesPrepay,
  resident: buildResidents, // standard flow; the 50059 flow uses buildResident50059 (see builderFor)
};

/**
 * ETL service of "Aff Implementation Tool - MRI Boston Post.xlsm". It only lists the generators that were already
 * ported (modules/*.etl.ts); it adds no logic of its own, so MRI BostonPost output is the same as before the source selector.
 */
export class MriBostonPostEtlService implements EtlService {
  readonly source: EtlSource = 'mri-boston-post';

  builderFor(id: ModuleId, options?: RunOptions): EtlBuilder | undefined {
    return id === 'resident' && options?.is50059 ? (buildResident50059 as EtlBuilder) : BUILDERS[id];
  }

  isImplemented(id: ModuleId, _options?: RunOptions): boolean {
    return id in BUILDERS;
  }
}
