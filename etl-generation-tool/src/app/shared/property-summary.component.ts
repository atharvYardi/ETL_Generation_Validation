import { ChangeDetectionStrategy, Component, input } from '@angular/core';

export interface PropertySummaryRow {
  code: string;
  /** ETL file names the property gets. */
  files: string[];
  rows: number;
}

/** Per property: how many ETL files were generated, which, and how many rows. */
@Component({
  selector: 'etl-property-summary',
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `
    @if (rows().length > 0) {
      <div class="table-scroll ps-scroll">
        <table class="simple-table">
          <thead><tr><th>Property Code</th><th>ETLs generated</th><th>ETL files</th><th>Rows</th></tr></thead>
          <tbody>
            @for (r of rows(); track r.code) {
              <tr>
                <td><strong>{{ r.code }}</strong></td>
                <td>{{ r.files.length }}</td>
                <td>{{ r.files.join(', ') }}</td>
                <td>{{ r.rows }}</td>
              </tr>
            }
          </tbody>
        </table>
      </div>
    } @else {
      <p class="muted">No ETL rows were generated.</p>
    }
  `,
  styles: `
    .ps-scroll { max-height: 16rem; overflow: auto; }
    .simple-table th:nth-child(1) { width: 16%; }
    .simple-table th:nth-child(2) { width: 9.5rem; }
    .simple-table th:nth-child(4) { width: 6rem; }
    .simple-table td:nth-child(3) { overflow-wrap: anywhere; }
  `,
})
export class PropertySummaryComponent {
  readonly rows = input.required<PropertySummaryRow[]>();
}
