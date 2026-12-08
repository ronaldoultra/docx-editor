// The **Fields** pane of `<docx-report-designer>` (`angular-report-designer`: "Fields pane").
//
// It shows the field catalog as a tree. An entry that the caret's list scope cannot reach shows
// as unavailable, with the reason. Activating a value entry inserts a field marker at the caret;
// activating a list entry, or its "wrap as list" button, wraps the selection as a list. Each list
// has a **Count** row, and each number or currency field below a list has **Sum**, **Average**,
// **Minimum**, and **Maximum** rows, which insert an aggregate marker at the caret. The
// **System** group comes last: **Page number** and **Total pages** insert Word page fields in a
// header or a footer, and **Issue time** inserts a `dx:sys:now` marker in any story. The
// **Insert list table** button opens the list table dialog through the `report.insertListTable`
// control, so its enabled state and its reason come from the engine.
//
// An available value entry or list entry also drags onto the page with Angular CDK. A drag
// does not start on an unavailable entry, an aggregate or system row, or a read-only document;
// in preview the pane is not in the DOM. A row click still activates the row. On each move the
// pane checks the position under the pointer with the designer drop check, which does not move
// the caret, and shows the outline and the reason for an invalid target. Near the top or bottom
// edge of the pages, the pages scroll (`Editor.dragAutoScroll`), as in the text blocks pane. A
// field dropped on a valid position goes there, and the focus goes back to the document. A
// refused drop, or a drop off the pages, changes nothing and shows the reason in the pane status.
// A list dropped on a valid position moves the caret there and opens the **Insert list table**
// dialog with that list.
//
// The drop mode radio group (`report-designer-textbox-fields` design D5) picks where a dropped
// value entry goes: **In the text**, or **Text box**. In **Text box** mode a value entry drag
// shows the snapped planned box and the snap guides, as a text block drag does, and the drop
// inserts a field box at that place as one undo step. Alt bypasses the snap. A list entry does
// not drag in that mode. A change of the mode changes neither the document nor the selection.
//
// The tree follows the WAI-ARIA tree pattern: one tab stop, arrow keys move, Right and Left
// expand and collapse, Home and End go to the ends, and Enter or Space activates.

import {
  CdkDrag,
  CdkDragPreview,
  CdkDropList,
  type CdkDragEnd,
  type CdkDragMove,
} from '@angular/cdk/drag-drop';
import {
  ChangeDetectionStrategy,
  Component,
  ElementRef,
  NgZone,
  computed,
  inject,
  input,
  model,
  signal,
  untracked,
  type InputSignal,
  type ModelSignal,
  type Signal,
} from '@angular/core';
import {
  TEMPLATE_SYSTEM_FIELDS,
  hostWindowOf,
  type TemplateDesignerResult,
  type TemplateSystemField,
} from '@docx-editor.dev/core/editor';
import type { TemplateAggregateKind, TemplateCatalogEntry } from '@docx-editor.dev/core/template';
import { injectDocxEditor } from '../context';
import { DocxDropFeedbackComponent } from '../drop-overlay/drop-feedback.component';
import { injectEditorCommand } from '../editor-command';
import { injectEditorHostDocument, injectEditorState } from '../editor-state';
import { injectTranslation } from '../i18n';
import { planBoxDrop } from '../snap/box-drop-plan';
import { injectSnapState } from '../snap/snap-state';
import {
  OUTSIDE_PAGE_REFUSAL,
  fieldBoxDropTarget,
  fieldDropKey,
  fieldDropTarget,
  type DocxReportFieldDropMode,
  type FieldBoxDropTarget,
  type FieldDropTarget,
} from './field-drop';
import { DocxReportListTableDialogComponent } from './list-table-dialog.component';
import type { ReportDesignerState } from './report-designer-state';
import { fieldBoxMessage, refusalMessage } from './report-designer-refusals';
import { REPORT_FIELDS_PANE_STYLES } from './report-designer-panes.styles';

/** One visible row of the tree. */
interface FieldRow {
  /**
   * The row key: the catalog key, with `#<kind>` for an aggregate row. The system rows start
   * with `@`, which no catalog key holds.
   */
  readonly key: string;
  /** The catalog entry, or null for a row of the **System** group. */
  readonly entry: TemplateCatalogEntry | null;
  /** The system field of the row, `group` for the **System** group row, or null. */
  readonly system: TemplateSystemField | 'group' | null;
  /** The aggregate that the row inserts over `entry`, or null for the entry itself. */
  readonly aggregate: TemplateAggregateKind | null;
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

/** The aggregates of a number or currency field below a list. */
const NUMERIC_AGGREGATES: readonly TemplateAggregateKind[] = ['sum', 'avg', 'min', 'max'];

/** The aggregates that an entry offers: `count` for a list, the numeric ones for a number. */
function aggregatesOf(entry: TemplateCatalogEntry): readonly TemplateAggregateKind[] {
  if (entry.type === 'list') return ['count'];
  if ((entry.type === 'number' || entry.type === 'currency') && entry.scope !== '') {
    return NUMERIC_AGGREGATES;
  }
  return [];
}

/** The key of the **System** group row. */
const SYSTEM_GROUP_KEY = '@system';

function actionOf(entry: TemplateCatalogEntry | null): FieldAction {
  if (!entry) return null;
  if (entry.type === 'list') return 'list';
  if (entry.type === 'image') return 'image';
  if (entry.type === 'object') return null;
  return 'field';
}

/** What a row drops on the page: a field marker, a list, or nothing. */
type FieldDragKind = 'field' | 'list';

/**
 * What a row drags as: an available value entry drags as a field, an available list entry as
 * a list. An aggregate row, a system row, and an unavailable entry do not drag. In `'textbox'`
 * mode a list entry does not drag either.
 */
function dragKindOf(row: FieldRow, mode: DocxReportFieldDropMode): FieldDragKind | null {
  if (row.system !== null || row.aggregate !== null || row.reason !== null) return null;
  const action = actionOf(row.entry);
  if (action === 'list') return mode === 'textbox' ? null : 'list';
  return action === 'field' ? action : null;
}

/** The drop modes, in the order of the radio group. */
const DROP_MODES: readonly DocxReportFieldDropMode[] = ['text', 'textbox'];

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
  imports: [
    CdkDrag,
    CdkDragPreview,
    CdkDropList,
    DocxDropFeedbackComponent,
    DocxReportListTableDialogComponent,
  ],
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
    <div
      class="docx-report-fields__mode"
      role="radiogroup"
      data-testid="docx-report-field-drop-mode"
      [attr.aria-label]="t()('report.fields.dropMode.label')"
    >
      @for (option of dropModes; track option) {
        <button
          type="button"
          role="radio"
          class="docx-report-fields__mode-option"
          [attr.data-docx-field-drop-mode]="option"
          [attr.aria-checked]="dropMode() === option"
          (mousedown)="$event.preventDefault()"
          (click)="dropMode.set(option)"
        >
          {{ dropModeLabel(option) }}
        </button>
      }
    </div>
    @if (catalogEmpty()) {
      <p class="docx-report-pane__empty">{{ t()('report.fields.empty') }}</p>
    }
    @if (rows().length > 0) {
      <ul
        role="tree"
        class="docx-report-tree"
        cdkDropList
        cdkDropListSortingDisabled
        [attr.aria-labelledby]="titleId"
        (keydown)="onKeydown($event)"
      >
        @for (row of rows(); track row.key) {
          <li
            role="treeitem"
            class="docx-report-tree__item"
            [attr.data-key]="row.key"
            [attr.aria-label]="row.aggregate ? aggregateLabel(row) : null"
            [attr.aria-level]="row.level"
            [attr.aria-expanded]="row.expandable ? row.expanded : null"
            [attr.aria-disabled]="row.reason !== null ? true : null"
            [attr.title]="dragReason(row)"
            [attr.aria-selected]="row.key === tabKey()"
            [attr.tabindex]="row.key === tabKey() ? 0 : -1"
            [class.docx-report-tree__item--unavailable]="row.reason !== null"
            [style.padding-inline-start.px]="(row.level - 1) * 14 + 6"
            cdkDrag
            cdkDragPreviewContainer="parent"
            [cdkDragData]="row"
            [cdkDragDisabled]="!canDrag() || dragKind(row) === null"
            (cdkDragStarted)="onDragStarted()"
            (cdkDragMoved)="onDragMoved($event, row)"
            (cdkDragEnded)="onDragEnded($event, row)"
            (click)="onRowClick(row)"
            (focus)="activeKey.set(row.key)"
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
              @if (row.aggregate; as aggregate) {
                <span class="docx-report-tree__name">{{ kindName(aggregate) }}</span>
              } @else if (row.system; as system) {
                <span class="docx-report-tree__name">{{ systemName(system) }}</span>
              } @else if (row.entry; as entry) {
                <span class="docx-report-tree__name">{{ entry.name }}</span>
                <span class="docx-report-tree__type">{{ entry.type }}</span>
              }
              @if (!row.aggregate && row.entry?.type === 'list' && row.reason === null) {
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
            <div
              *cdkDragPreview
              class="docx-report-fields__preview"
              data-testid="docx-report-field-drag-preview"
            >
              <span>{{ row.entry?.name }}</span>
            </div>
          </li>
        }
      </ul>
    }
    <p class="docx-report-pane__status" role="status" aria-live="polite">{{ status() }}</p>
    <docx-drop-feedback
      variant="field"
      [message]="dropMessage()"
      [rect]="dropRect()"
      [point]="dragPoint()"
    />
  `,
})
export class DocxReportFieldsPaneComponent {
  /** The designer state that the pane reads and acts on. */
  readonly state: InputSignal<ReportDesignerState> = input.required<ReportDesignerState>();

  /** Where a dropped value entry goes. The radio group sets it, so bind it two ways. */
  readonly dropMode: ModelSignal<DocxReportFieldDropMode> = model<DocxReportFieldDropMode>('text');

  /** @internal */
  protected readonly dropModes = DROP_MODES;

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

  /** True while the document takes edits: a read-only designer drags nothing. @internal */
  protected readonly canDrag: Signal<boolean> = injectEditorState((snapshot) => snapshot.editable);

  /** The latest drop target while an entry drags. @internal */
  protected readonly dropTarget = signal<FieldDropTarget | FieldBoxDropTarget | null>(null);
  /** The pointer while the target is invalid: the reason badge follows it. @internal */
  protected readonly dragPoint = signal<Readonly<{ x: number; y: number }> | null>(null);
  /** The translated reason of an invalid target, or `''`. @internal */
  protected readonly dropMessage: Signal<string> = computed(() => {
    const target = this.dropTarget();
    return target && !target.valid ? fieldBoxMessage(this.t(), target.refusal) : '';
  });
  /** The region to outline for an invalid target, or null. @internal */
  protected readonly dropRect = computed(() => {
    const target = this.dropTarget();
    return target && !target.valid ? target.rect : null;
  });

  private readonly host = inject<ElementRef<HTMLElement>>(ElementRef);
  private readonly zone = inject(NgZone);
  private readonly editor = injectDocxEditor();
  private readonly hostDocument = injectEditorHostDocument();
  private readonly snapState = injectSnapState();
  /** The entry and position of the last drop check, so a move in place skips the check. */
  private dropKey: string | null = null;
  /** True from a drag start until the click that may follow its release. */
  private dragged = false;
  /** The rows whose open state the person changed: a list starts open, a number closed. */
  private readonly toggled = signal<ReadonlySet<string>>(new Set());

  /** True when the catalog has no entry: the pane says so above the **System** group. @internal */
  protected readonly catalogEmpty: Signal<boolean> = computed(
    () => (this.state().catalog()?.roots.length ?? 0) === 0
  );

  /** The visible rows, in tree order. @internal */
  protected readonly rows: Signal<readonly FieldRow[]> = computed(() => {
    const catalog = this.state().catalog();
    if (!catalog) return [];
    const scope = this.state().scope();
    const toggled = this.toggled();
    const t = this.t();
    const rows: FieldRow[] = [];
    // An explicit stack: the catalog nesting comes from file data.
    type Pending =
      | { entry: TemplateCatalogEntry; level: number; parent: string | null; aggregate: null }
      | {
          entry: TemplateCatalogEntry;
          level: number;
          parent: string;
          aggregate: TemplateAggregateKind;
        };
    const stack: Pending[] = [];
    for (let index = catalog.roots.length - 1; index >= 0; index -= 1) {
      stack.push({ entry: catalog.roots[index]!, level: 1, parent: null, aggregate: null });
    }
    while (stack.length > 0) {
      const { entry, level, parent, aggregate } = stack.pop()!;
      if (aggregate !== null) {
        // A total of a field in the caret's own list element reads one value, not a list.
        const reason =
          aggregate !== 'count' && entry.scope === scope
            ? t('report.refusal.aggregateWithoutList')
            : null;
        const key = `${entry.key}#${aggregate}`;
        rows.push({
          key,
          entry,
          system: null,
          aggregate,
          level,
          expandable: false,
          expanded: false,
          reason,
          parent,
        });
        continue;
      }
      const aggregates = aggregatesOf(entry);
      const expandable = entry.children.length > 0 || aggregates.length > 0;
      // A list starts open; a number starts closed, so its totals do not crowd the tree.
      const openByDefault = entry.children.length > 0;
      const expanded = expandable && openByDefault !== toggled.has(entry.key);
      const blocked = actionOf(entry) === null ? null : blockedScope(entry, scope);
      const reason =
        blocked === null
          ? null
          : blocked === ''
            ? t('report.refusal.outOfScope')
            : t('report.fields.outOfList', { list: blocked });
      rows.push({
        key: entry.key,
        entry,
        system: null,
        aggregate: null,
        level,
        expandable,
        expanded,
        reason,
        parent,
      });
      if (!expanded) continue;
      // The aggregate rows come after the entry's own children.
      for (let index = aggregates.length - 1; index >= 0; index -= 1) {
        stack.push({ entry, level: level + 1, parent: entry.key, aggregate: aggregates[index]! });
      }
      for (let index = entry.children.length - 1; index >= 0; index -= 1) {
        stack.push({
          entry: entry.children[index]!,
          level: level + 1,
          parent: entry.key,
          aggregate: null,
        });
      }
    }
    this.pushSystemRows(rows, toggled);
    return rows;
  });

  /** The key of the row with the tab stop: the active row, or the first row. @internal */
  protected readonly tabKey: Signal<string | null> = computed(() => {
    const rows = this.rows();
    const active = this.activeKey();
    return rows.some((row) => row.key === active) ? active : (rows[0]?.key ?? null);
  });

  /**
   * Activate a row: insert its field or its aggregate, or wrap the selection as its list or
   * image.
   */
  activate(row: FieldRow): TemplateDesignerResult | null {
    if (row.system !== null && row.system !== 'group') return this.activateSystem(row);
    const action = row.aggregate ?? actionOf(row.entry);
    if (action === null) {
      if (row.expandable) this.toggle(row);
      return null;
    }
    if (row.reason !== null) {
      this.status.set(this.t()('report.fields.unavailable', { reason: row.reason }));
      return null;
    }
    const result = this.state().placeMarker(action, row.entry!.key);
    this.status.set(refusalMessage(this.t(), result));
    return result;
  }

  /** Insert the system field of a row at the caret. */
  private activateSystem(row: FieldRow): TemplateDesignerResult | null {
    if (row.reason !== null) {
      this.status.set(this.t()('report.fields.unavailable', { reason: row.reason }));
      return null;
    }
    const result = this.state().placeSystemField(row.system as TemplateSystemField);
    // `not-collapsed` names the list table; a system field has its own message.
    this.status.set(
      !result.ok && result.code === 'not-collapsed'
        ? this.t()('report.refusal.systemNotCollapsed')
        : refusalMessage(this.t(), result)
    );
    return result;
  }

  /**
   * Add the **System** group and, when it is open, its rows. The group starts open. A page field
   * outside a header or a footer is unavailable, with the reason.
   */
  private pushSystemRows(rows: FieldRow[], toggled: ReadonlySet<string>): void {
    const expanded = !toggled.has(SYSTEM_GROUP_KEY);
    rows.push({
      key: SYSTEM_GROUP_KEY,
      entry: null,
      system: 'group',
      aggregate: null,
      level: 1,
      expandable: true,
      expanded,
      reason: null,
      parent: null,
    });
    if (!expanded) return;
    const pageRefusal = this.state().pageFieldRefusal();
    const pageReason = pageRefusal ? refusalMessage(this.t(), pageRefusal) : null;
    for (const field of TEMPLATE_SYSTEM_FIELDS) {
      rows.push({
        key: `${SYSTEM_GROUP_KEY}#${field}`,
        entry: null,
        system: field,
        aggregate: null,
        level: 2,
        expandable: false,
        expanded: false,
        reason: field === 'now' ? null : pageReason,
        parent: SYSTEM_GROUP_KEY,
      });
    }
  }

  /** The name of a system row, such as "Issue time". @internal */
  protected systemName(system: TemplateSystemField | 'group'): string {
    return this.t()(`report.system.${system}`);
  }

  /** The name of an aggregate kind, such as "Sum". @internal */
  protected kindName(kind: TemplateAggregateKind): string {
    return this.t()(`report.kinds.${kind}`);
  }

  /** The accessible name of an aggregate row, such as "Sum of TOTAL". @internal */
  protected aggregateLabel(row: FieldRow): string {
    return this.t()('report.fields.aggregateOf', {
      kind: this.kindName(row.aggregate!),
      name: row.entry?.name ?? '',
    });
  }

  /** What a row drags as, or null when it does not drag. @internal */
  protected dragKind(row: FieldRow): FieldDragKind | null {
    return dragKindOf(row, this.dropMode());
  }

  /** The name of a drop mode, such as "Text box". @internal */
  protected dropModeLabel(mode: DocxReportFieldDropMode): string {
    return this.t()(`report.fields.dropMode.${mode}`);
  }

  /** Why an available list entry does not drag in `'textbox'` mode, or null. @internal */
  protected dragReason(row: FieldRow): string | null {
    if (this.dropMode() !== 'textbox' || row.reason !== null || row.aggregate !== null) {
      return null;
    }
    return actionOf(row.entry) === 'list' ? this.t()('report.fields.listNotInBox') : null;
  }

  /** @internal */
  protected onDragStarted(): void {
    this.dragged = true;
  }

  /**
   * Check the position under the pointer. Neither the hit test nor the designer check moves
   * the caret. @internal
   */
  protected onDragMoved(
    event: Pick<CdkDragMove<FieldRow>, 'pointerPosition'> & {
      readonly event?: MouseEvent | TouchEvent;
    },
    row: FieldRow
  ): void {
    const mode = untracked(this.dropMode);
    const kind = dragKindOf(row, mode);
    const editor = untracked(this.editor);
    const designer = untracked(this.state().designer);
    if (kind === null || !row.entry || !editor || !designer) return;
    const { x, y } = event.pointerPosition;
    // The pages scroll while the pointer stays near their top or bottom edge.
    this.zone.runOutsideAngular(() => editor.dragAutoScroll(x, y));
    const entry = { key: row.entry.key, kind };
    if (mode === 'textbox') {
      // The planned box follows the pointer, so each move plans it again.
      const target = this.boxTarget(row.entry.key, x, y, altKeyOf(event.event));
      if (target.valid)
        this.snapState?.show(target.plan.pageIndex, target.plan.guides, target.plan.box);
      else this.snapState?.clear();
      this.dropTarget.set(target);
      this.dragPoint.set(target.valid ? null : { x, y });
      return;
    }
    const position = editor.positionAtPoint(x, y);
    const key = fieldDropKey(entry, position);
    let target = untracked(this.dropTarget);
    if (key !== this.dropKey || target === null) {
      this.dropKey = key;
      target = fieldDropTarget(designer, entry, position, untracked(this.hostDocument), x, y);
      this.dropTarget.set(target);
    }
    this.dragPoint.set(target.valid ? null : { x, y });
  }

  /**
   * Drop the entry at the release point: insert a field there, or show why it cannot go
   * there. @internal
   */
  protected onDragEnded(
    event: Pick<CdkDragEnd<FieldRow>, 'dropPoint'> & { readonly event?: MouseEvent | TouchEvent },
    row: FieldRow
  ): void {
    this.dropKey = null;
    this.dropTarget.set(null);
    this.dragPoint.set(null);
    this.snapState?.clear();
    untracked(this.editor)?.stopDragAutoScroll();
    // Let the click that may follow this release see the flag, then clear it.
    hostWindowOf(this.host.nativeElement).setTimeout(() => (this.dragged = false), 0);
    this.drop(row, event.dropPoint.x, event.dropPoint.y, altKeyOf(event.event));
  }

  /**
   * The field box target of a value entry at client pixels `(x, y)`, with the box snapped
   * through the root snap state. `bypass` does not snap.
   */
  private boxTarget(key: string, x: number, y: number, bypass: boolean): FieldBoxDropTarget {
    const editor = untracked(this.editor)!;
    const designer = untracked(this.state().designer)!;
    const state = this.snapState;
    return fieldBoxDropTarget(
      editor,
      designer,
      { key, kind: 'field' },
      untracked(this.hostDocument),
      x,
      y,
      () => planBoxDrop(editor, state, state ? untracked(state.options) : null, true, x, y, bypass)
    );
  }

  /** Drop a row at client pixels `(x, y)`. A refusal changes nothing. */
  private drop(row: FieldRow, x: number, y: number, bypass: boolean): void {
    const mode = untracked(this.dropMode);
    const kind = dragKindOf(row, mode);
    const editor = untracked(this.editor);
    const designer = untracked(this.state().designer);
    if (kind === null || !row.entry || !editor || !designer) return;
    if (mode === 'textbox' && kind === 'field') {
      // The box goes where its ghost was: the snapped place, anchored to the margin.
      const target = this.boxTarget(row.entry.key, x, y, bypass);
      if (!target.valid) {
        this.status.set(fieldBoxMessage(this.t(), target.refusal));
        return;
      }
      const at = { clientX: x, clientY: y, ...target.plan.position };
      this.status.set(fieldBoxMessage(this.t(), this.state().placeFieldBox(row.entry.key, at)));
      return;
    }
    const at = editor.positionAtPoint(x, y);
    if (!at) {
      this.status.set(refusalMessage(this.t(), OUTSIDE_PAGE_REFUSAL));
      return;
    }
    if (kind === 'field') {
      // The insert runs the same drop check, and keeps the selection when it refuses.
      this.status.set(
        refusalMessage(this.t(), this.state().placeMarker('field', row.entry.key, at))
      );
      return;
    }
    // A list moves the caret and opens the **Insert list table** dialog with the list chosen.
    this.status.set(refusalMessage(this.t(), this.state().openListTableAt(row.entry.key, at)));
  }

  /** @internal */
  protected onRowClick(row: FieldRow): void {
    // A release after a drag can still send a click. The drop already ran.
    if (this.dragged) {
      this.dragged = false;
      return;
    }
    this.activeKey.set(row.key);
    // A row that inserts nothing only opens or closes; every other row acts.
    if (row.aggregate === null && row.expandable && actionOf(row.entry) === null) {
      this.toggle(row);
    } else this.activate(row);
  }

  /** @internal */
  protected onKeydown(event: KeyboardEvent): void {
    const rows = this.rows();
    if (rows.length === 0) return;
    const current = Math.max(
      0,
      rows.findIndex((row) => row.key === this.tabKey())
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
          target = rows.findIndex((candidate) => candidate.key === row.parent);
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
    if (target !== null && target >= 0) this.focusRow(rows[target]!.key);
  }

  /** The twisty only expands or collapses its row. It never activates the row. @internal */
  protected onTwistyClick(row: FieldRow): void {
    this.activeKey.set(row.key);
    this.toggle(row);
  }

  private toggle(row: FieldRow): void {
    this.toggled.update((keys) => {
      const next = new Set(keys);
      if (next.has(row.key)) next.delete(row.key);
      else next.add(row.key);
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

/** True when Alt is held during a drag event: the drop does not snap. */
function altKeyOf(event: MouseEvent | TouchEvent | undefined): boolean {
  return event?.altKey === true;
}
