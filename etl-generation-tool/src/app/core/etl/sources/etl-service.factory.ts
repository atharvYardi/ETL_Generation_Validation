import { DEFAULT_ETL_SOURCE, EtlSource } from './etl-source';
import { EtlService } from './etl-service';
import { MriBostonPostEtlService } from './mri-boston-post-etl.service';
import { RealPageEtlService } from './realpage-etl.service';

const instances = new Map<EtlSource, EtlService>();

/**
 * Factory: the ETL service that generates the files of the selected ETL source. A missing / unknown source gives MRI BostonPost,
 * so every caller that does not know about the selector keeps its old behaviour. Services are created on first use only.
 */
export function etlServiceFor(source?: EtlSource): EtlService {
  const key: EtlSource = source === 'realpage' ? 'realpage' : source === 'mri-boston-post' ? 'mri-boston-post' : DEFAULT_ETL_SOURCE;
  let service = instances.get(key);
  if (!service) {
    service = key === 'realpage' ? new RealPageEtlService() : new MriBostonPostEtlService();
    instances.set(key, service);
  }
  return service;
}
