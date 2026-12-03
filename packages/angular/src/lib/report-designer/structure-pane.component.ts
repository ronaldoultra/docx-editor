// The **Structure** pane of `<docx-report-designer>` (`angular-report-designer`: "Structure pane").
//
// It shows the marker outline as a tree: each list or condition holds the markers inside it.
// Activating an entry selects the marker in the document. Each entry gives a rename action, which
// edits the written path in place, and a remove action, which removes the marker and keeps its
// content.
//
// The tree follows the WAI-ARIA tree pattern: one tab stop, arrow keys move, Right and Left
// expand and collapse, Home and End go to the ends, and Enter or Space activates. F2 renames and
// Delete removes the entry with the tab stop.

import {
  ChangeDetectionStrategy,
  Component,
  ElementRef,
  Injector,
  afterNextRender,
  computed,
  inject,
  input,
  signal,
  type InputSignal,
  type Signal,
} from '@angular/core';
import type { TemplateDesignerResult, TemplateOutlineEntry } from '@docx-editor.dev/core/editor';
import { injectTranslation } from '../i18n';
import type { ReportDesignerState } from './report-designer-state';
import { REPORT_STRUCTURE_PANE_STYLES } from './report-designer-panes.styles';
import { refusalMessage } from './report-designer-refusals';

/** One visible row of the tree. */
interface StructureRow {
  readonly entry: TemplateOutlineEntry;
  /** A key that stays the same across outline refreshes while the marker stays. */
  readonly key: string;
  readonly level: number;
  readonly expandable: boolean;
  readonly expanded: boolean;
  /** The key of the parent row, or null at the top. */
  readonly parent: string | null;
}

/** The stable key of an outline entry: its control, or its paragraph and position. */
function keyOf(entry: TemplateOutlineEntry): string {
  return entry.form === 'control' ? entry.nodeId : `${entry.nodeId}#${entry.index}`;
}

/** @internal */
@Component({
  selector: 'docx-report-structure-pane',
  changeDetection: ChangeDetectionStrategy.OnPush,
  host: { class: 'docx-report-pane', 'data-testid': 'docx-report-structure-pane' },
  styles: REPORT_STRUCTURE_PANE_STYLES,
  template: `
    <h2 class="docx-report-pane__title" [id]="titleId">{{ t()('report.panes.structure') }}</h2>
    @if (rows().length === 0) {
      <p class="docx-report-pane__empty">{{ t()('report.structure.empty') }}</p>
    } @else {
      <ul
        role="tree"
        class="docx-report-tree"
        [attr.aria-labelledby]="titleId"
        (keydown)="onKeydown($event)"
      >
        @for (row of rows(); track row.key) {
          <li
            role="treeitem"
            class="docx-report-tree__item"
            [attr.data-key]="row.key"
            [attr.data-kind]="row.entry.kind"
            [attr.data-path]="row.entry.path"
            [attr.aria-level]="row.level"
            [attr.aria-expanded]="row.expandable ? row.expanded : null"
            [attr.aria-selected]="row.key === tabKey()"
            [attr.tabindex]="row.key === tabKey() ? 0 : -1"
            [class.docx-report-tree__item--invalid]="row.entry.kind === 'invalid'"
            [style.padding-inline-start.px]="(row.level - 1) * 14 + 6"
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
              <span class="docx-report-tree__type">{{ kindLabel(row.entry) }}</span>
              @if (row.key === editingKey()) {
                <input
                  class="docx-report-tree__rename"
                  data-testid="docx-report-rename-input"
                  [attr.aria-label]="t()('report.inspector.path')"
                  [value]="row.entry.path"
                  (click)="$event.stopPropagation()"
                  (keydown)="onRenameKeydown($event, row)"
                  (blur)="cancelRename()"
                />
              } @else {
                <span class="docx-report-tree__name">{{ row.entry.path }}</span>
                <span class="docx-report-tree__actions">
                  <button
                    type="button"
                    tabindex="-1"
                    class="docx-report-tree__action"
                    data-testid="docx-report-rename"
                    (click)="$event.stopPropagation(); startRename(row)"
                  >
                    {{ t()('report.structure.rename') }}
                  </button>
                  <button
                    type="button"
                    tabindex="-1"
                    class="docx-report-tree__action"
                    data-testid="docx-report-remove"
                    (click)="$event.stopPropagation(); remove(row)"
                  >
                    {{ t()('report.structure.remove') }}
                  </button>
                </span>
              }
            </span>
          </li>
        }
      </ul>
    }
    <p class="docx-report-pane__status" role="status" aria-live="polite">{{ status() }}</p>
  `,
})
export class DocxReportStructurePaneComponent {
  /** The designer state that the pane reads and acts on. */
  readonly state: InputSignal<ReportDesignerState> = input.required<ReportDesignerState>();

  /** @internal */
  protected readonly t = injectTranslation().t;
  /** @internal */
  protected readonly titleId = `docx-report-structure-${nextPaneId++}`;
  /** The key of the row that holds the tab stop. @internal */
  protected readonly activeKey = signal<string | null>(null);
  /** The key of the row whose path is being edited. @internal */
  protected readonly editingKey = signal<string | null>(null);
  /** The message of the last refused action. @internal */
  protected readonly status = signal('');

  private readonly host = inject<ElementRef<HTMLElement>>(ElementRef);
  private readonly injector = inject(Injector);
  private readonly collapsed = signal<ReadonlySet<string>>(new Set());

  /** The visible rows, in document order. @internal */
  protected readonly rows: Signal<readonly StructureRow[]> = computed(() => {
    const markers = this.state().markers();
    const collapsed = this.collapsed();
    const byIndex = new Map<number, TemplateOutlineEntry>();
    const hasChildren = new Set<number>();
    for (const entry of markers) {
      byIndex.set(entry.index, entry);
      if (entry.parent !== null) hasChildren.add(entry.parent);
    }
    // A parent comes before its children in document order, so one pass gives each level and
    // whether a collapsed ancestor hides the entry.
    const levels = new Map<number, number>();
    const hidden = new Set<number>();
    const rows: StructureRow[] = [];
    for (const entry of markers) {
      const parent = entry.parent === null ? undefined : byIndex.get(entry.parent);
      const level = parent ? (levels.get(parent.index) ?? 1) + 1 : 1;
      levels.set(entry.index, level);
      const key = keyOf(entry);
      if (parent && (hidden.has(parent.index) || collapsed.has(keyOf(parent)))) {
        hidden.add(entry.index);
        continue;
      }
      const expandable = hasChildren.has(entry.index);
      rows.push({
        entry,
        key,
        level,
        expandable,
        expanded: expandable && !collapsed.has(key),
        parent: parent ? keyOf(parent) : null,
      });
    }
    return rows;
  });

  /** The key of the row with the tab stop: the active row, or the first row. @internal */
  protected readonly tabKey: Signal<string | null> = computed(() => {
    const rows = this.rows();
    const active = this.activeKey();
    return rows.some((row) => row.key === active) ? active : (rows[0]?.key ?? null);
  });

  /** Select the marker of a row in the document. */
  activate(row: StructureRow): boolean {
    this.status.set('');
    return this.state().selectMarker(row.entry);
  }

  /** Give the marker of a row a new written path. */
  rename(row: StructureRow, path: string): TemplateDesignerResult {
    const result = this.state().retagMarker(row.entry, { path: path.trim() });
    this.status.set(refusalMessage(this.t(), result));
    return result;
  }

  /** Remove the marker of a row. Its content stays in the document. */
  remove(row: StructureRow): TemplateDesignerResult {
    const rows = this.rows();
    const index = rows.findIndex((candidate) => candidate.key === row.key);
    const result = this.state().removeMarker(row.entry);
    this.status.set(refusalMessage(this.t(), result));
    if (result.ok) {
      // The tab stop moves to the next row, or the previous one at the end. The children of a
      // removed control stay, one level up.
      const next = rows[index + 1] ?? rows[index - 1];
      this.activeKey.set(next?.key ?? null);
    }
    return result;
  }

  /** Show the path editor of a row and focus it. @internal */
  protected startRename(row: StructureRow): void {
    this.activeKey.set(row.key);
    this.editingKey.set(row.key);
    afterNextRender(
      () => {
        const field = this.host.nativeElement.querySelector<HTMLInputElement>(
          '.docx-report-tree__rename'
        );
        field?.focus();
        field?.select();
      },
      { injector: this.injector }
    );
  }

  /** @internal */
  protected cancelRename(): void {
    this.editingKey.set(null);
  }

  /** @internal */
  protected onRenameKeydown(event: KeyboardEvent, row: StructureRow): void {
    // The tree keys do not apply inside the path editor.
    event.stopPropagation();
    if (event.key === 'Escape') {
      event.preventDefault();
      this.endRename(row.key);
      return;
    }
    if (event.key !== 'Enter') return;
    event.preventDefault();
    const field = event.target as HTMLInputElement;
    const result = this.rename(row, field.value);
    if (result.ok) this.endRename(row.key);
  }

  /** @internal */
  protected kindLabel(entry: TemplateOutlineEntry): string {
    return this.t()(`report.kinds.${entry.kind}`);
  }

  /** @internal */
  protected onRowClick(row: StructureRow): void {
    this.activeKey.set(row.key);
    this.activate(row);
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
      case 'F2':
        this.startRename(row);
        break;
      case 'Delete':
        this.remove(row);
        this.focusActiveAfterRender();
        break;
      default:
        return;
    }
    event.preventDefault();
    if (target !== null && target >= 0) this.focusRow(rows[target]!.key);
  }

  /** Close the path editor and put the focus back on its row. */
  private endRename(key: string): void {
    this.editingKey.set(null);
    this.activeKey.set(key);
    this.focusActiveAfterRender();
  }

  private focusActiveAfterRender(): void {
    afterNextRender(
      () => {
        const key = this.tabKey();
        if (key !== null) this.focusRow(key);
      },
      { injector: this.injector }
    );
  }

  /** The twisty only expands or collapses its row. It never activates the row. @internal */
  protected onTwistyClick(row: StructureRow): void {
    this.activeKey.set(row.key);
    this.toggle(row);
  }

  private toggle(row: StructureRow): void {
    this.collapsed.update((keys) => {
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
