import { HttpClient } from '@angular/common/http';
import { Injectable, inject } from '@angular/core';
import { firstValueFrom } from 'rxjs';
import { CellValue, WorksheetAdapter } from '../utils/worksheet-adapter';
import { sanitizeTemplateSheet } from '../utils/template-sanitize';
import { ValidationPlatformService } from './validation-platform.service';

type TemplateCell = CellValue | { f: string };

@Injectable({ providedIn: 'root' })
export class WorkbookTemplateService {
  private readonly http = inject(HttpClient);
  private readonly platform = inject(ValidationPlatformService);

  async loadTemplateSheets(platformId = this.platform.platformId()): Promise<Map<string, WorksheetAdapter>> {
    const def = this.platform.allPlatforms().find((p) => p.id === platformId) ?? this.platform.platform();
    const raw = await firstValueFrom(
      this.http.get<Record<string, TemplateCell[][]>>(def.templateAssetPath),
    );
    const map = new Map<string, WorksheetAdapter>();
    for (const [name, rows] of Object.entries(raw)) {
      const matrix: CellValue[][] = rows.map((row) =>
        row.map((cell) => {
          if (cell && typeof cell === 'object' && 'f' in cell) {
            return String(cell.f);
          }
          return cell as CellValue;
        }),
      );
      sanitizeTemplateSheet(name, matrix);
      map.set(name, WorksheetAdapter.fromMatrix(name, matrix));
    }
    return map;
  }
}
