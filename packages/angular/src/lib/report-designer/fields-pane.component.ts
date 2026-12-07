// The **Fields** pane of `<docx-report-designer>` (`angular-report-designer`: "Fields pane").
//
// It shows the field catalog as a tree. An entry that the caret's list scope cannot reach shows
// as unavailable, with the reason. Activating a value entry inserts a field marker at the caret;
// activating a list entry, or its "wrap as list" button, wraps the selection as a list. The
// **Insert list table** button opens the list table dialog through the `report.insertListTable`
// control, so its enabled state and its reason come from the engine.
//
// The tree follows the WAI-ARIA tree pattern: one tab stop, arrow keys move, Right and Left
// expand and collapse, Home and End go to the ends, and Enter or Space activates.

import {
  ChangeDetectionStrategy,
  Component,
  ElementRef,
  computed,
  inject,
  input,
  signal,
  type InputSignal,
  type Signal,
} from '@angular/core';
import type { TemplateDesignerResult } from '@docx-editor.dev/core/editor';
import type { TemplateCatalogEntry } from '@docx-editor.dev/core/template';
import { injectEditorCommand } from '../editor-command';
import { injectTranslation } from '../i18n';
import { DocxReportListTableDialogComponent } from './list-table-dialog.component';
import type { ReportDesignerState } from './report-designer-state';
import { refusalMessage } from './report-designer-refusals';
import { REPORT_FIELDS_PANE_STYLES } from './report-designer-panes.styles';

/** One visible row of the tree. */
interface FieldRow {
  readonly entry: TemplateCatalogEntry;
  readonly level: number;
  readonly expandable: boolean;
  readonly expanded: boolean;
  /** Null when the entry is available at the caret. */
  readonly reason: string | null;
  /** The parent row key, or null at the top. */
  readonly parent: string | null;
}

/** What the person can do with an entry. */
type FieldAction = 'field' | 'list' | 'image' | null;

function actionOf(entry: TemplateCatalogEntry): FieldAction {
  if (entry.type === 'list') return 'list';
  if (entry.type === 'image') return 'image';
  if (entry.type === 'object') return null;
  return 'field';
}

/**
 * Whether a marker at `scope` can use an entry: the entry is in the scope, or outside every
 * list. Null when it can, otherwise the list scope the caret must move into, or `''` when the
 * entry belongs to an outer list element that the scope cannot reach.
 */
function blockedScope(entry: TemplateCatalogEntry, scope: string): string | null {
  if (entry.scope === scope || entry.scope === '') return null;
  return scope === '' || entry.scope.startsWith(`${scope}.`) ? entry.scope : '';
}

/** @internal */
@Component({
  selector: 'docx-report-fields-pane',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxReportListTableDialogComponent],
  host: { class: 'docx-report-pane', 'data-testid': 'docx-report-fields-pane' },
  styles: REPORT_FIELDS_PANE_STYLES,
  template: `
    <h2 class="docx-report-pane__title" [id]="titleId">{{ t()('report.panes.fields') }}</h2>
    <button
      type="button"
      class="docx-report-pane__button"
      data-testid="docx-report-insert-list-table"
      [disabled]="!insertListTable.isEnabled()"
      [attr.title]="insertListTable.disabledReason()"
      [attr.aria-expanded]="state().listTableOpen()"
      (click)="insertListTable.execute()"
    >
      {{ t()('report.toolbar.insertListTable') }}
    </button>
    @if (!insertListTable.isEnabled() && insertListTable.disabledReason(); as reason) {
      <p class="docx-report-pane__note" data-testid="docx-report-insert-list-table-reason">
        {{ reason }}
      </p>
    }
    <docx-report-list-table-dialog [state]="state()" />
    @if (rows().length === 0) {
      <p class="docx-report-pane__empty">{{ t()('report.fields.empty') }}</p>
    } @else {
      <ul
        role="tree"
        class="docx-report-tree"
        [attr.aria-labelledby]="titleId"
        (keydown)="onKeydown($event)"
      >
        @for (row of rows(); track row.entry.key) {
          <li
            role="treeitem"
            class="docx-report-tree__item"
            [attr.data-key]="row.entry.key"
            [attr.aria-level]="row.level"
            [attr.aria-expanded]="row.expandable ? row.expanded : null"
            [attr.aria-disabled]="row.reason !== null ? true : null"
            [attr.aria-selected]="row.entry.key === tabKey()"
            [attr.tabindex]="row.entry.key === tabKey() ? 0 : -1"
            [class.docx-report-tree__item--unavailable]="row.reason !== null"
            [style.padding-inline-start.px]="(row.level - 1) * 14 + 6"
            (click)="onRowClick(row)"
            (focus)="activeKey.set(row.entry.key)"
          >
            <span class="docx-report-tree__label">
              @if (row.expandable) {
                <span
                  class="docx-report-tree__twisty"
                  aria-hidden="true"
                  data-testid="docx-report-twisty"
                  (click)="$event.stopPropagation(); onTwistyClick(row)"
                  >{{ row.expanded ? '▾' : '▸' }}</span
                >
              }
              <span class="docx-report-tree__name">{{ row.entry.name }}</span>
              <span class="docx-report-tree__type">{{ row.entry.type }}</span>
              @if (row.entry.type === 'list' && row.reason === null) {
                <button
                  type="button"
                  tabindex="-1"
                  class="docx-report-tree__action"
                  data-testid="docx-report-wrap-list"
                  (click)="$event.stopPropagation(); activate(row)"
                >
                  {{ t()('report.fields.wrapAsList') }}
                </button>
              }
            </span>
            @if (row.reason !== null) {
              <span class="docx-report-tree__reason">{{
                t()('report.fields.unavailable', { reason: row.reason })
              }}</span>
            }
          </li>
        }
      </ul>
    }
    <p class="docx-report-pane__status" role="status" aria-live="polite">{{ status() }}</p>
  `,
})
export class DocxReportFieldsPaneComponent {
  /** The designer state that the pane reads and acts on. */
  readonly state: InputSignal<ReportDesignerState> = input.required<ReportDesignerState>();

  /** @internal */
  protected readonly t = injectTranslation().t;
  /** @internal */
  protected readonly titleId = `docx-report-fields-${nextPaneId++}`;
  /** The key of the row that holds the tab stop. @internal */
  protected readonly activeKey = signal<string | null>(null);
  /** The message of the last refused action. @internal */
  protected readonly status = signal('');
  /** The `report.insertListTable` control: its state, and the press that opens the dialog. */
  protected readonly insertListTable = injectEditorCommand('report.insertListTable');

  private readonly host = inject<ElementRef<HTMLElement>>(ElementRef);
  private readonly collapsed = signal<ReadonlySet<string>>(new Set());

  /** The visible rows, in tree order. @internal */
  protected readonly rows: Signal<readonly FieldRow[]> = computed(() => {
    const catalog = this.state().catalog();
    if (!catalog) return [];
    const scope = this.state().scope();
    const collapsed = this.collapsed();
    const t = this.t();
    const rows: FieldRow[] = [];
    // An explicit stack: the catalog nesting comes from file data.
    const stack: { entry: TemplateCatalogEntry; level: number; parent: string | null }[] = [];
    for (let index = catalog.roots.length - 1; index >= 0; index -= 1) {
      stack.push({ entry: catalog.roots[index]!, level: 1, parent: null });
    }
    while (stack.length > 0) {
      const { entry, level, parent } = stack.pop()!;
      const expandable = entry.children.length > 0;
      const expanded = expandable && !collapsed.has(entry.key);
      const blocked = actionOf(entry) === null ? null : blockedScope(entry, scope);
      const reason =
        blocked === null
          ? null
          : blocked === ''
            ? t('report.refusal.outOfScope')
            : t('report.fields.outOfList', { list: blocked });
      rows.push({ entry, level, expandable, expanded, reason, parent });
      if (!expanded) continue;
      for (let index = entry.children.length - 1; index >= 0; index -= 1) {
        stack.push({ entry: entry.children[index]!, level: level + 1, parent: entry.key });
      }
    }
    return rows;
  });

  /** The key of the row with the tab stop: the active row, or the first row. @internal */
  protected readonly tabKey: Signal<string | null> = computed(() => {
    const rows = this.rows();
    const active = this.activeKey();
    return rows.some((row) => row.entry.key === active) ? active : (rows[0]?.entry.key ?? null);
  });

  /** Activate a row: insert its field, or wrap the selection as its list or image. */
  activate(row: FieldRow): TemplateDesignerResult | null {
    const action = actionOf(row.entry);
    if (action === null) {
      if (row.expandable) this.toggle(row);
      return null;
    }
    if (row.reason !== null) {
      this.status.set(this.t()('report.fields.unavailable', { reason: row.reason }));
      return null;
    }
    const result = this.state().placeMarker(action, row.entry.key);
    this.status.set(refusalMessage(this.t(), result));
    return result;
  }

  /** @internal */
  protected onRowClick(row: FieldRow): void {
    this.activeKey.set(row.entry.key);
    if (row.expandable && actionOf(row.entry) !== 'list') this.toggle(row);
    else this.activate(row);
  }

  /** @internal */
  protected onKeydown(event: KeyboardEvent): void {
    const rows = this.rows();
    if (rows.length === 0) return;
    const current = Math.max(
      0,
      rows.findIndex((row) => row.entry.key === this.tabKey())
    );
    const row = rows[current]!;
    let target: number | null = null;
    switch (event.key) {
      case 'ArrowDown':
        target = Math.min(rows.length - 1, current + 1);
        break;
      case 'ArrowUp':
        target = Math.max(0, current - 1);
        break;
      case 'Home':
        target = 0;
        break;
      case 'End':
        target = rows.length - 1;
        break;
      case 'ArrowRight':
        if (row.expandable && !row.expanded) this.toggle(row);
        else if (row.expanded) target = current + 1;
        break;
      case 'ArrowLeft':
        if (row.expanded) this.toggle(row);
        else if (row.parent !== null) {
          target = rows.findIndex((candidate) => candidate.entry.key === row.parent);
        }
        break;
      case 'Enter':
      case ' ':
        this.activate(row);
        break;
      default:
        return;
    }
    event.preventDefault();
    if (target !== null && target >= 0) this.focusRow(rows[target]!.entry.key);
  }

  /** The twisty only expands or collapses its row. It never activates the row. @internal */
  protected onTwistyClick(row: FieldRow): void {
    this.activeKey.set(row.entry.key);
    this.toggle(row);
  }

  private toggle(row: FieldRow): void {
    this.collapsed.update((keys) => {
      const next = new Set(keys);
      if (next.has(row.entry.key)) next.delete(row.entry.key);
      else next.add(row.entry.key);
      return next;
    });
  }

  private focusRow(key: string): void {
    this.activeKey.set(key);
    for (const item of this.host.nativeElement.querySelectorAll<HTMLElement>('[role=treeitem]')) {
      if (item.dataset['key'] === key) {
        item.focus();
        return;
      }
    }
  }
}

let nextPaneId = 0;
