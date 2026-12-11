// The **Insert list table** dialog of `<docx-report-designer>` (`angular-report-designer`:
// "Insert list table dialog").
//
// It lists the lists that the caret's scope can reach, and chooses the dropped list after a list
// drop from the **Fields** pane (`listTableInitialList`). For the chosen list, it lists the item
// fields, each with a check box, a header label that starts as the field name, and buttons that
// move it up or down. A totals row offers a sum check box for each `number` or `currency`
// column. **Insert** runs the list table action of the designer; a refusal shows its reason and
// keeps the dialog open.
//
// Every control is a native form control or button, so the dialog works with the keyboard only.
// Escape closes it.

import {
  ChangeDetectionStrategy,
  Component,
  ElementRef,
  Injector,
  afterNextRender,
  computed,
  effect,
  inject,
  input,
  linkedSignal,
  signal,
  untracked,
  type InputSignal,
  type Signal,
} from '@angular/core';
import type { TemplateDesignerResult } from '@docx-editor.dev/core/editor';
import type { TemplateCatalogEntry } from '@docx-editor.dev/core/template';
import { injectTranslation } from '../i18n';
import type { ReportDesignerState } from './report-designer-state';
import { refusalMessage } from './report-designer-refusals';
import { REPORT_LIST_TABLE_DIALOG_STYLES } from './report-designer-panes.styles';

/** One field of the list item, as the dialog edits it. */
interface ColumnDraft {
  readonly key: string;
  readonly name: string;
  /** True for a `number` or `currency` field, which can have a sum. */
  readonly numeric: boolean;
  readonly checked: boolean;
  readonly label: string;
  readonly sum: boolean;
}

/** The catalog types that a list table column cannot hold. */
const NOT_A_COLUMN: ReadonlySet<string> = new Set(['list', 'object', 'image']);

/** The deepest object nesting the field walk follows. The catalog comes from file data. */
const MAX_DEPTH = 32;

/** The lists that a marker at `scope` can reach: those of the scope, and the root lists. */
function listsAt(roots: readonly TemplateCatalogEntry[], scope: string): TemplateCatalogEntry[] {
  const lists: TemplateCatalogEntry[] = [];
  const stack: { entry: TemplateCatalogEntry; depth: number }[] = [];
  for (let index = roots.length - 1; index >= 0; index -= 1) {
    stack.push({ entry: roots[index]!, depth: 0 });
  }
  while (stack.length > 0) {
    const { entry, depth } = stack.pop()!;
    if (entry.type === 'list' && (entry.scope === scope || entry.scope === '')) lists.push(entry);
    if (depth >= MAX_DEPTH) continue;
    for (let index = entry.children.length - 1; index >= 0; index -= 1) {
      stack.push({ entry: entry.children[index]!, depth: depth + 1 });
    }
  }
  return lists;
}

/** The value fields of one list item: its own fields and those of its objects, not sub-lists. */
function itemFields(list: TemplateCatalogEntry): ColumnDraft[] {
  const fields: ColumnDraft[] = [];
  const stack: { entry: TemplateCatalogEntry; depth: number }[] = [];
  for (let index = list.children.length - 1; index >= 0; index -= 1) {
    stack.push({ entry: list.children[index]!, depth: 0 });
  }
  while (stack.length > 0) {
    const { entry, depth } = stack.pop()!;
    if (entry.type === 'object' && depth < MAX_DEPTH) {
      for (let index = entry.children.length - 1; index >= 0; index -= 1) {
        stack.push({ entry: entry.children[index]!, depth: depth + 1 });
      }
    }
    if (NOT_A_COLUMN.has(entry.type)) continue;
    fields.push({
      key: entry.key,
      name: entry.path,
      numeric: entry.type === 'number' || entry.type === 'currency',
      checked: false,
      label: entry.name,
      sum: false,
    });
  }
  return fields;
}

/** @internal */
@Component({
  selector: 'docx-report-list-table-dialog',
  changeDetection: ChangeDetectionStrategy.OnPush,
  styles: REPORT_LIST_TABLE_DIALOG_STYLES,
  template: `
    @if (state().listTableOpen()) {
      <div
        role="dialog"
        class="docx-report-dialog"
        data-testid="docx-report-list-table-dialog"
        [attr.aria-labelledby]="titleId"
        (keydown.escape)="$event.stopPropagation(); close()"
      >
        <h3 class="docx-report-pane__subtitle" [id]="titleId">
          {{ t()('report.listTable.title') }}
        </h3>
        @if (lists().length === 0) {
          <p class="docx-report-pane__empty">{{ t()('report.listTable.noList') }}</p>
        } @else {
          <div class="docx-report-form__row">
            <label [for]="listId">{{ t()('report.listTable.list') }}</label>
            <select
              #listSelect
              data-testid="docx-report-list-table-list"
              [id]="listId"
              [value]="listKey()"
              (change)="chooseList($any($event.target).value)"
            >
              @for (list of lists(); track list.key) {
                <option [value]="list.key" [selected]="list.key === listKey()">
                  {{ list.key }}
                </option>
              }
            </select>
          </div>
          <fieldset class="docx-report-dialog__columns">
            <legend>{{ t()('report.listTable.columns') }}</legend>
            @for (column of columns(); track column.key; let index = $index, last = $last) {
              <div class="docx-report-dialog__column" [attr.data-key]="column.key">
                <input
                  type="checkbox"
                  data-testid="docx-report-list-table-check"
                  [id]="checkId(index)"
                  [checked]="column.checked"
                  (change)="update(index, { checked: $any($event.target).checked })"
                />
                <label [for]="checkId(index)">{{ column.name }}</label>
                <input
                  type="text"
                  data-testid="docx-report-list-table-label"
                  [attr.aria-label]="t()('report.listTable.label', { name: column.name })"
                  [value]="column.label"
                  [disabled]="!column.checked"
                  (input)="update(index, { label: $any($event.target).value })"
                />
                <button
                  type="button"
                  data-testid="docx-report-list-table-up"
                  [attr.aria-label]="t()('report.listTable.moveUp', { name: column.name })"
                  [disabled]="index === 0"
                  (click)="move(index, -1)"
                >
                  ↑
                </button>
                <button
                  type="button"
                  data-testid="docx-report-list-table-down"
                  [attr.aria-label]="t()('report.listTable.moveDown', { name: column.name })"
                  [disabled]="last"
                  (click)="move(index, 1)"
                >
                  ↓
                </button>
                @if (totals() && column.numeric) {
                  <label class="docx-report-dialog__sum">
                    <input
                      type="checkbox"
                      data-testid="docx-report-list-table-sum"
                      [checked]="column.sum"
                      [disabled]="!column.checked"
                      (change)="update(index, { sum: $any($event.target).checked })"
                    />
                    {{ t()('report.listTable.sum') }}
                  </label>
                }
              </div>
            }
          </fieldset>
          <label class="docx-report-dialog__totals">
            <input
              type="checkbox"
              data-testid="docx-report-list-table-totals"
              [checked]="totals()"
              (change)="totals.set($any($event.target).checked)"
            />
            {{ t()('report.listTable.totals') }}
          </label>
        }
        <p class="docx-report-pane__status" role="alert">{{ status() }}</p>
        <div class="docx-report-dialog__buttons">
          <button
            type="button"
            data-testid="docx-report-list-table-insert"
            [disabled]="lists().length === 0"
            (click)="insert()"
          >
            {{ t()('report.listTable.insert') }}
          </button>
          <button type="button" data-testid="docx-report-list-table-cancel" (click)="close()">
            {{ t()('report.listTable.cancel') }}
          </button>
        </div>
      </div>
    }
  `,
})
export class DocxReportListTableDialogComponent {
  /** The designer state that the dialog reads and acts on. */
  readonly state: InputSignal<ReportDesignerState> = input.required<ReportDesignerState>();

  /** @internal */
  protected readonly t = injectTranslation().t;
  private readonly id = nextDialogId++;
  /** @internal */
  protected readonly titleId = `docx-report-list-table-${this.id}`;
  /** @internal */
  protected readonly listId = `docx-report-list-table-${this.id}-list`;
  /** The message of the last refused insert. @internal */
  protected readonly status = signal('');
  /** True when the table gets a totals row. @internal */
  protected readonly totals = signal(false);

  private readonly host = inject<ElementRef<HTMLElement>>(ElementRef);
  private readonly injector = inject(Injector);

  /** The lists that the caret's scope can reach. @internal */
  protected readonly lists: Signal<readonly TemplateCatalogEntry[]> = computed(() => {
    const catalog = this.state().catalog();
    return catalog ? listsAt(catalog.roots, this.state().scope()) : [];
  });

  /**
   * The key of the chosen list: the dropped list when the lists hold it, else the first list.
   * It starts again when the lists change. @internal
   */
  protected readonly listKey = linkedSignal<string>(() => this.startList());

  /** The fields of the chosen list, as the person checks, labels, and orders them. @internal */
  protected readonly columns = linkedSignal<readonly ColumnDraft[]>(() => {
    const list = this.lists().find((entry) => entry.key === this.listKey());
    return list ? itemFields(list) : [];
  });

  constructor() {
    // Each time the dialog opens, it starts again, and the focus goes to its first control.
    effect(() => {
      const state = this.state();
      if (!state.listTableOpen()) {
        // A closed dialog forgets the dropped list, so the next open from the button starts
        // with the first list.
        untracked(() => state.listTableInitialList.set(null));
        return;
      }
      untracked(() => {
        this.status.set('');
        this.totals.set(false);
        this.listKey.set(this.startList());
      });
      afterNextRender(() => this.focusFirst(), { injector: this.injector });
    });
  }

  /** The list to choose first: the dropped list when the lists hold it, else the first list. */
  private startList(): string {
    const lists = this.lists();
    const initial = this.state().listTableInitialList();
    if (initial !== null && lists.some((entry) => entry.key === initial)) return initial;
    return lists[0]?.key ?? '';
  }

  /** @internal */
  protected checkId(index: number): string {
    return `docx-report-list-table-${this.id}-check-${index}`;
  }

  /** @internal */
  protected chooseList(key: string): void {
    this.listKey.set(key);
  }

  /** @internal */
  protected update(index: number, change: Partial<ColumnDraft>): void {
    this.columns.update((columns) =>
      columns.map((column, at) => (at === index ? { ...column, ...change } : column))
    );
  }

  /** Move a column one place up (`-1`) or down (`1`), and keep the focus on its button. */
  protected move(index: number, step: -1 | 1): void {
    const target = index + step;
    const columns = [...this.columns()];
    if (target < 0 || target >= columns.length) return;
    [columns[index], columns[target]] = [columns[target]!, columns[index]!];
    this.columns.set(columns);
    const key = columns[target]!.key;
    const testId = step < 0 ? 'docx-report-list-table-up' : 'docx-report-list-table-down';
    afterNextRender(
      () => {
        const row = this.rowOf(key);
        const button = row?.querySelector<HTMLButtonElement>(`[data-testid=${testId}]`);
        (button && !button.disabled ? button : row?.querySelector<HTMLElement>('input'))?.focus();
      },
      { injector: this.injector }
    );
  }

  /** Run the list table action. On success the dialog closes and the document has the focus. */
  insert(): TemplateDesignerResult | null {
    const chosen = this.columns().filter((column) => column.checked);
    if (chosen.length === 0) {
      this.status.set(this.t()('report.listTable.noColumn'));
      return null;
    }
    const sums = this.totals() ? chosen.filter((column) => column.numeric && column.sum) : [];
    const result = this.state().insertListTable({
      list: this.listKey(),
      columns: chosen.map((column) => ({ path: column.key, label: column.label })),
      ...(this.totals()
        ? {
            totals: {
              columns: sums.map((column) => column.key),
              label: this.t()('report.listTable.totalLabel'),
            },
          }
        : {}),
    });
    if (result.ok) this.state().listTableOpen.set(false);
    else this.status.set(refusalMessage(this.t(), result));
    return result;
  }

  /** Close the dialog with no change, and give the focus back to the document. */
  close(): void {
    this.state().listTableOpen.set(false);
    this.state().focusDocument();
  }

  private rowOf(key: string): HTMLElement | null {
    for (const row of this.host.nativeElement.querySelectorAll<HTMLElement>(
      '.docx-report-dialog__column'
    )) {
      if (row.dataset['key'] === key) return row;
    }
    return null;
  }

  private focusFirst(): void {
    const dialog = this.host.nativeElement.querySelector<HTMLElement>('[role=dialog]');
    dialog?.querySelector<HTMLElement>('select, input, button:not([disabled])')?.focus();
  }
}

let nextDialogId = 0;
