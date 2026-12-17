import { Injectable, computed, inject } from '@angular/core';
import { EtlSourceService } from '../../core/services/etl-source.service';
import type { EtlSource } from '../../core/etl/sources/etl-source';
import {
  VALIDATION_PLATFORMS,
  type ValidationPlatformDefinition,
  type ValidationPlatformId,
} from '../models/validation-platform.models';

/**
 * The Validation platform follows the ETL Source chosen in the shared header dropdown
 * (RealPage -> realpage, MRI BostonPost -> bostonpost), so both tools use one selector.
 */
const SOURCE_TO_PLATFORM: Record<EtlSource, ValidationPlatformId> = {
  realpage: 'realpage',
  'mri-boston-post': 'bostonpost',
};
const PLATFORM_TO_SOURCE: Record<ValidationPlatformId, EtlSource> = {
  realpage: 'realpage',
  bostonpost: 'mri-boston-post',
};

@Injectable({ providedIn: 'root' })
export class ValidationPlatformService {
  private readonly etlSource = inject(EtlSourceService);

  readonly platformId = computed<ValidationPlatformId>(() => SOURCE_TO_PLATFORM[this.etlSource.source()]);

  /** The platform the Validation data (uploads, results, session) currently belongs to. */
  appliedPlatformId: ValidationPlatformId = this.platformId();

  readonly platform = computed(
    () => VALIDATION_PLATFORMS.find((p) => p.id === this.platformId()) ?? VALIDATION_PLATFORMS[0],
  );

  readonly isRealPage = computed(() => this.platformId() === 'realpage');
  readonly isBostonPost = computed(() => this.platformId() === 'bostonpost');

  setPlatform(id: ValidationPlatformId): void {
    this.etlSource.set(PLATFORM_TO_SOURCE[id]);
  }

  allPlatforms(): ValidationPlatformDefinition[] {
    return VALIDATION_PLATFORMS;
  }
}
