import { Injectable, computed, signal } from '@angular/core';
import { DEFAULT_ETL_SOURCE, ETL_SOURCES, EtlSource, etlSourceInfo, isEtlSource } from '../etl/sources/etl-source';

const STORAGE_KEY = 'etl-generation-tool.etl-source.v1';

/** The ETL Source selected in the header (MRI BostonPost / RealPage). Remembered in the browser; MRI BostonPost until the user picks another. */
@Injectable({ providedIn: 'root' })
export class EtlSourceService {
  readonly sources = ETL_SOURCES;
  private readonly _source = signal<EtlSource>(this.load());
  readonly source = this._source.asReadonly();
  readonly info = computed(() => etlSourceInfo(this._source()));

  private load(): EtlSource {
    try {
      const raw = typeof localStorage !== 'undefined' ? localStorage.getItem(STORAGE_KEY) : null;
      if (isEtlSource(raw)) return raw;
    } catch {
      /* storage unavailable: default source */
    }
    return DEFAULT_ETL_SOURCE;
  }

  set(source: EtlSource): void {
    if (!isEtlSource(source) || source === this._source()) return;
    this._source.set(source);
    try {
      localStorage.setItem(STORAGE_KEY, source);
    } catch {
      /* the selection still applies for this session */
    }
  }
}
