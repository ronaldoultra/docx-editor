// The open panel of `<docx-editor-keywords>`. It exists only while the pane is open: it scans the
// document and marks the placeholders, and its destruction ends both. The value draft and the
// highlight switch live in the pane, so they survive a close.

import { ChangeDetectionStrategy, Component, computed, input, output, signal } from '@angular/core';
import type { Signal } from '@angular/core';
import { injectEditorState } from '../editor-state';
import { CLOSE_PATH } from '../navigation/navigation-icons';
import type { DocxEditorTranslate } from '../root.directive';
import { DocxChromeIconComponent } from '../toolbar/chrome-icon.component';
import { guardToolbarMousedown } from '../toolbar/toolbar-registry';
import type {
  DocxKeywordMatch,
  DocxKeywordOptions,
  DocxKeywordReplaceOutcome,
} from './keyword-replace';
import { injectDocxKeywords } from './keywords';
import type { DocxKeywordKey } from './keywords-pane-options';
import { KEYWORDS_PANEL_STYLES } from './keywords-pane.styles';

/** The highlight set of the pane, apart from a host `injectDocxKeywords` call. */
const PANE_HIGHLIGHT_NAME = 'docx-keywords-pane';

/** One row of the pane: a host key, a document key, or both. @internal */
export interface DocxKeywordRow {
  readonly key: string;
  readonly label: string;
  readonly description: string | undefined;
  readonly matches: readonly DocxKeywordMatch[];
}

/** A value field edit. @internal */
export interface DocxKeywordValueEdit {
  readonly key: string;
  readonly value: string;
}

/**
 * The rows of the pane: host keys in host order, then the other document keys in document
 * order. With `caseSensitive: false`, keys compare in lower case.
 *
 * @internal
 */
export function keywordRows(
  hostKeys: readonly DocxKeywordKey[],
  matches: readonly DocxKeywordMatch[],
  caseSensitive: boolean
): readonly DocxKeywordRow[] {
  const norm = (key: string) => (caseSensitive ? key : key.toLowerCase());
  const byKey = new Map<string, DocxKeywordMatch[]>();
  const firstKey = new Map<string, string>();
  for (const match of matches) {
    const id = norm(match.key);
    const list = byKey.get(id);
    if (list) list.push(match);
    else {
      byKey.set(id, [match]);
      firstKey.set(id, match.key);
    }
  }
  const rows: DocxKeywordRow[] = [];
  const seen = new Set<string>();
  for (const host of hostKeys) {
    const id = norm(host.key);
    if (seen.has(id)) continue;
    seen.add(id);
    rows.push({
      key: host.key,
      label: host.label ?? host.key,
      description: host.description,
      matches: byKey.get(id) ?? [],
    });
  }
  for (const [id, list] of byKey) {
    if (seen.has(id)) continue;
    rows.push({
      key: firstKey.get(id)!,
      label: firstKey.get(id)!,
      description: undefined,
      matches: list,
    });
  }
  return rows;
}

/**
 * The open keywords panel.
 *
 * @internal
 */
@Component({
  selector: 'docx-keywords-panel',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxChromeIconComponent],
  styles: KEYWORDS_PANEL_STYLES,
  host: {
    class: 'docx-keywords__panel',
    role: 'region',
    '[attr.aria-label]': "label()('keywords.ariaLabel')",
  },
  template: `
    <div class="docx-keywords__header">
      <span class="docx-keywords__title" [textContent]="heading()"></span>
      <button
        type="button"
        class="docx-keywords__icon-button"
        data-docx-keywords-close
        [attr.aria-label]="label()('keywords.closePane')"
        [attr.title]="label()('keywords.closePane')"
        (mousedown)="guard($event)"
        (click)="closeRequest.emit()"
      >
        <svg [docxChromeIcon]="closeIcon"></svg>
      </button>
    </div>
    @if (insertList().length > 0) {
      <section class="docx-keywords__section">
        <h3 class="docx-keywords__heading" [textContent]="label()('keywords.insert')"></h3>
        <div class="docx-keywords__chips">
          @for (key of insertList(); track key) {
            <button
              type="button"
              class="docx-keywords__chip"
              data-docx-keywords-insert
              [attr.data-keyword]="key"
              [disabled]="!editable()"
              [attr.title]="readOnlyReason()"
              [textContent]="placeholder(key)"
              (mousedown)="guard($event)"
              (click)="insert(key)"
            ></button>
          }
        </div>
      </section>
    }
    <label class="docx-keywords__switch">
      <input
        type="checkbox"
        data-docx-keywords-highlight
        [checked]="highlight()"
        (change)="highlightChange.emit($any($event.target).checked)"
      />
      <span [textContent]="label()('keywords.highlight')"></span>
    </label>
    <section class="docx-keywords__section docx-keywords__list" data-docx-keywords-list>
      <h3 class="docx-keywords__heading" [textContent]="label()('keywords.found')"></h3>
      @for (row of rows(); track row.key) {
        <div
          class="docx-keywords__row"
          [attr.data-keyword]="row.key"
          [attr.data-found]="row.matches.length > 0 ? 'true' : 'false'"
        >
          <div class="docx-keywords__row-head">
            <span class="docx-keywords__label" [textContent]="row.label"></span>
            <span
              class="docx-keywords__count"
              data-docx-keywords-count
              [textContent]="
                row.matches.length > 0
                  ? label()('keywords.count', { count: row.matches.length })
                  : label()('keywords.notFound')
              "
            ></span>
          </div>
          @if (row.description) {
            <p class="docx-keywords__description" [textContent]="row.description"></p>
          }
          <div class="docx-keywords__row-edit">
            <input
              type="text"
              data-docx-keywords-value
              [attr.aria-label]="label()('keywords.valueLabel', { key: row.label })"
              [value]="values().get(row.key) ?? ''"
              (input)="valueChange.emit({ key: row.key, value: $any($event.target).value })"
            />
            @if (row.matches.length > 0) {
              <button
                type="button"
                class="docx-keywords__goto"
                data-docx-keywords-goto
                [attr.aria-label]="label()('keywords.goToLabel', { key: row.label })"
                [attr.title]="label()('keywords.goToLabel', { key: row.label })"
                [textContent]="label()('keywords.goTo')"
                (mousedown)="guard($event)"
                (click)="goTo(row)"
              ></button>
            }
          </div>
        </div>
      } @empty {
        <p class="docx-keywords__empty" [textContent]="label()('keywords.empty')"></p>
      }
    </section>
    <button
      type="button"
      class="docx-keywords__replace"
      data-docx-keywords-replace
      [disabled]="!canReplace()"
      [attr.title]="readOnlyReason()"
      [textContent]="label()('keywords.replace')"
      (mousedown)="guard($event)"
      (click)="replace()"
    ></button>
    @if (summary(); as text) {
      <p
        class="docx-keywords__summary"
        role="status"
        data-docx-keywords-summary
        [textContent]="text"
      ></p>
    }
  `,
})
export class DocxKeywordsPanelComponent {
  /** The keys that the host knows. */
  readonly hostKeys = input<readonly DocxKeywordKey[]>([]);
  /** The keys of the insert buttons, or `undefined` for every listed key. */
  readonly insertKeys = input<readonly string[] | undefined>(undefined);
  /** The value draft. */
  readonly values = input<ReadonlyMap<string, string>>(new Map());
  /** Whether the placeholders are marked on the pages. */
  readonly highlight = input(true);
  /** The delimiters and key matching. */
  readonly options = input<DocxKeywordOptions | undefined>(undefined);
  /** The label translator. */
  readonly label = input.required<DocxEditorTranslate>();
  /** The pane title. */
  readonly heading = input('');

  /** The user edits a value field. */
  readonly valueChange = output<DocxKeywordValueEdit>();
  /** The user turns the highlight switch on or off. */
  readonly highlightChange = output<boolean>();
  /** The replace action ran. */
  readonly replaced = output<DocxKeywordReplaceOutcome>();
  /** The user asks to close the pane. */
  readonly closeRequest = output<void>();

  private readonly keywords = injectDocxKeywords(() => ({
    ...this.options(),
    highlight: this.highlight(),
    highlightName: PANE_HIGHLIGHT_NAME,
  }));
  /** The index of the last match that each key went to. */
  private readonly jumps = new Map<string, number>();

  protected readonly closeIcon: readonly string[] = [CLOSE_PATH];
  protected readonly editable: Signal<boolean> = injectEditorState((snapshot) => snapshot.editable);
  protected readonly summary = signal('');

  protected readonly rows: Signal<readonly DocxKeywordRow[]> = computed(() =>
    keywordRows(this.hostKeys(), this.keywords.matches(), this.options()?.caseSensitive ?? true)
  );
  protected readonly insertList: Signal<readonly string[]> = computed(
    () => this.insertKeys() ?? this.rows().map((row) => row.key)
  );
  protected readonly canReplace: Signal<boolean> = computed(() => {
    const values = this.values();
    return (
      this.editable() &&
      this.rows().some((row) => row.matches.length > 0 && (values.get(row.key) ?? '') !== '')
    );
  });
  /** The reason that insert and replace are off in viewing mode, else `null`. */
  protected readonly readOnlyReason: Signal<string | null> = computed(() =>
    this.editable() ? null : this.label()('keywords.viewingMode')
  );

  protected guard(event: Event): void {
    guardToolbarMousedown(event);
  }

  protected placeholder(key: string): string {
    const options = this.options();
    return `${options?.open ?? '{{'} ${key} ${options?.close ?? '}}'}`;
  }

  protected insert(key: string): void {
    const inserted = this.keywords.insert(key);
    this.summary.set(inserted ? '' : this.label()('keywords.insertFailed'));
  }

  /** Select the next placeholder of the row, and show its page. */
  protected goTo(row: DocxKeywordRow): void {
    if (row.matches.length === 0) return;
    const index = ((this.jumps.get(row.key) ?? -1) + 1) % row.matches.length;
    this.jumps.set(row.key, index);
    this.keywords.select(row.matches[index]!);
  }

  protected replace(): void {
    // Only filled values count: an empty field keeps its placeholder.
    const values = new Map([...this.values()].filter(([, value]) => value !== ''));
    const outcome = this.keywords.replaceAll(values);
    const t = this.label();
    const parts = [t('keywords.summary.replaced', { count: outcome.replaced })];
    if (outcome.skipped > 0) parts.push(t('keywords.summary.skipped', { count: outcome.skipped }));
    if (outcome.missingKeys.length > 0)
      parts.push(t('keywords.summary.missing', { keys: outcome.missingKeys.join(', ') }));
    this.summary.set(parts.join(' · '));
    this.jumps.clear();
    this.replaced.emit(outcome);
  }
}
