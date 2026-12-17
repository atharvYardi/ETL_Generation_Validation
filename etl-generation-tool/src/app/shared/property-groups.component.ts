import { ChangeDetectionStrategy, Component, computed, input } from '@angular/core';
import { PropertyGrouping } from '../core/services/etl-state.service';

/** Property-wise grouping of the selected files, shown before generation. */
@Component({
  selector: 'etl-property-groups',
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `
    @if (grouping().status === 'scanning') {
      <p class="muted pg-note">Checking which property each file belongs to…</p>
    }
    @if ((showCodes() && grouping().groups.length > 0) || grouping().unrecognised.length > 0) {
      <div class="pg">
        @if (showCodes()) {
          <p class="pg-title">
            @if (!codesOnly()) { <strong>Files by property</strong> }
            <span class="chip chip-ready">{{ grouping().groups.length }} propert{{ grouping().groups.length === 1 ? 'y' : 'ies' }}{{ codesOnly() ? ' found in your files' : '' }}</span>
          </p>
        }
        @if (showCodes() && grouping().groups.length > 0 && codesOnly()) {
          <ul class="pg-codes" aria-label="Property codes">
            @for (g of grouping().groups; track g.code) { <li class="pg-code">{{ g.code }}</li> }
          </ul>
        } @else if (showCodes() && grouping().groups.length > 0) {
          <div class="table-scroll pg-scroll">
            <table class="simple-table">
              <thead>
                <tr>
                  <th>Property Code</th>
                  @if (!codesOnly()) { <th>Files</th><th>Found by</th> }
                </tr>
              </thead>
              <tbody>
                @for (g of grouping().groups; track g.code) {
                  <tr>
                    <td><strong>{{ g.code }}</strong></td>
                    @if (!codesOnly()) {
                      <td>
                        @for (f of g.files; track f.name) { <div>{{ f.name }} <span class="muted">· {{ label(f.role) }}</span></div> }
                      </td>
                      <td class="muted">{{ g.files[0].how }}</td>
                    }
                  </tr>
                }
              </tbody>
            </table>
          </div>
        }
        @if (grouping().unrecognised.length > 0) {
          <div class="alert alert-warn pg-warn">
            <strong>Property not recognised for {{ grouping().unrecognised.length }} file(s)</strong> — rows from them are filed under "_Unassigned":
            @for (f of grouping().unrecognised; track f.name) { <div>{{ f.name }} <span class="muted">· {{ f.how }}</span></div> }
          </div>
        }
      </div>
    }
  `,
  styles: `
    .pg { margin-top: 0.9rem; }
    .pg-title { display: flex; align-items: center; gap: 0.5rem; flex-wrap: wrap; margin-bottom: 0.4rem; }
    .pg-scroll { max-height: 14rem; overflow: auto; }
    .pg-codes { list-style: none; margin: 0; padding: 0.2rem 0 0; display: flex; flex-wrap: wrap; gap: 0.4rem; max-height: 9rem; overflow: auto; }
    .pg-code { padding: 0.25rem 0.7rem; border: 1px solid var(--border-color); border-radius: 999px; background: #fff; font-weight: var(--font-weight-bold); font-size: var(--font-size-body); }
    .pg-warn { margin-top: 0.5rem; font-size: var(--font-size-body); }
    .pg-note { font-size: var(--font-size-small); margin-top: 0.6rem; }
  `,
})
export class PropertyGroupsComponent {
  readonly grouping = input.required<PropertyGrouping>();
  /** Input id -> label shown next to a file. */
  readonly labels = input<Record<string, string>>({});
  /** Dashboard view: only the property codes (no title, file names or "found by" column). */
  readonly codesOnly = input(false);
  /** false = no property count / property codes (only the "property not recognised" warning, when there is one). */
  readonly showCodes = input(true);

  private readonly map = computed(() => this.labels());

  protected label(role: string): string {
    return this.map()[role] ?? role;
  }
}
