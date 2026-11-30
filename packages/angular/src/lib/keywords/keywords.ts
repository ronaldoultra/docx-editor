// Keyword placeholders of the enclosing editor root as signals, with no UI. The scan and every
// write run outside the Angular zone; only the signal updates enter it.

import { NgZone, computed, effect, inject, signal, untracked, type Signal } from '@angular/core';
import type { HighlightOptions, HighlightRange } from '@docx-editor.dev/core/contracts/editor';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { injectDocxEditor } from '../context';
import { injectEditorState } from '../editor-state';
import { injectHighlights } from '../highlights/highlights';
import {
  findDocxKeywords,
  insertDocxKeyword,
  replaceDocxKeywordMatch,
  replaceDocxKeywords,
  type DocxKeywordMatch,
  type DocxKeywordOptions,
  type DocxKeywordReplaceOutcome,
  type DocxKeywordValues,
} from './keyword-replace';

/** The highlight set name of {@link injectDocxKeywords} when `highlightName` is omitted. */
const DEFAULT_HIGHLIGHT_NAME = 'docx-keywords';

const NO_MATCHES: readonly DocxKeywordMatch[] = Object.freeze([]);
const NO_RANGES: readonly HighlightRange[] = Object.freeze([]);

/** How {@link injectDocxKeywords} finds and marks placeholders. @public */
export interface DocxKeywordsInjectOptions extends DocxKeywordOptions {
  /** Mark every detected placeholder on the pages. Default: `false`. */
  readonly highlight?: boolean;
  /**
   * The highlight set name. Use a unique name for each call. Default: `'docx-keywords'`.
   */
  readonly highlightName?: string;
  /** The presentation of the marks, as `setHighlights()` takes it. */
  readonly highlightOptions?: HighlightOptions;
}

/** What {@link injectDocxKeywords} returns. @public */
export interface DocxKeywordsState {
  /** Every placeholder of the open document, in the order of `findDocxKeywords`. */
  readonly matches: Signal<readonly DocxKeywordMatch[]>;
  /** The keys of `matches`, once each, in document order. */
  readonly keys: Signal<readonly string[]>;
  /** True when the editor is editable and the document holds a placeholder. */
  readonly canReplace: Signal<boolean>;
  /** Replace every placeholder whose key has a value, in one undo step. */
  readonly replaceAll: (values: DocxKeywordValues) => DocxKeywordReplaceOutcome;
  /** Replace one placeholder of `matches` with `value`. Returns `false` when it stays. */
  readonly replaceOne: (match: DocxKeywordMatch, value: string) => boolean;
  /** Insert the placeholder of `key` at the selection. Returns `false` when nothing changes. */
  readonly insert: (key: string) => boolean;
  /** Select a placeholder of `matches` and show its page. Returns `false` when it is gone. */
  readonly select: (match: DocxKeywordMatch) => boolean;
  /** Scan the document again, for a change that the editor does not report. */
  readonly refresh: () => void;
}

const EMPTY_OUTCOME: DocxKeywordReplaceOutcome = Object.freeze({
  replaced: 0,
  skipped: 0,
  missingKeys: Object.freeze([]) as readonly string[],
  refused: Object.freeze([]) as DocxKeywordReplaceOutcome['refused'],
  applied: Object.freeze([]) as DocxKeywordReplaceOutcome['applied'],
});

function sameMatches(a: readonly DocxKeywordMatch[], b: readonly DocxKeywordMatch[]): boolean {
  if (a.length !== b.length) return false;
  return a.every((match, index) => {
    const other = b[index]!;
    return (
      match.blockId === other.blockId &&
      match.start === other.start &&
      match.raw === other.raw &&
      match.ranges.length === other.ranges.length &&
      match.ranges.every(
        (range, at) =>
          range.start === other.ranges[at]!.start && range.length === other.ranges[at]!.length
      )
    );
  });
}

/**
 * The keyword placeholders, such as `{{ person }}`, of the enclosing editor root, with no UI.
 * Call it in an injection context. `options` can read signals.
 *
 * `matches` and `keys` update after each document change. With `highlight: true`, the
 * placeholders are marked on the pages until the injection context is destroyed.
 *
 * @example
 * ```ts
 * readonly keywords = injectDocxKeywords(() => ({ highlight: true }));
 * replace(): void {
 *   this.keywords.replaceAll({ person: 'JOÃO' });
 * }
 * ```
 *
 * @public
 */
export function injectDocxKeywords(
  options: () => DocxKeywordsInjectOptions = () => ({})
): DocxKeywordsState {
  const editor = injectDocxEditor();
  const zone = inject(NgZone);
  const editable = injectEditorState((snapshot) => snapshot.editable);
  const matches = signal<readonly DocxKeywordMatch[]>(NO_MATCHES, { equal: sameMatches });
  const refreshTick = signal(0);
  // True while an action writes: each grouped write reports `change`, and one scan follows.
  let writing = false;

  const scanOptions = computed<DocxKeywordOptions>(
    () => {
      const { open, close, caseSensitive } = options();
      return { open, close, caseSensitive };
    },
    {
      equal: (a, b) =>
        a.open === b.open && a.close === b.close && a.caseSensitive === b.caseSensitive,
    }
  );

  const scan = (instance: DocxEditorInstance, scanWith: DocxKeywordOptions) => {
    const found = zone.runOutsideAngular(() => findDocxKeywords(instance, scanWith));
    zone.run(() => matches.set(found));
  };

  effect((onCleanup) => {
    const instance = editor();
    const scanWith = scanOptions();
    refreshTick();
    untracked(() => {
      if (!instance) {
        matches.set(NO_MATCHES);
        return;
      }
      scan(instance, scanWith);
      const off = zone.runOutsideAngular(() =>
        instance.on('change', () => {
          if (!writing) scan(instance, scanWith);
        })
      );
      onCleanup(off);
    });
  });

  injectHighlights(
    () => options().highlightName ?? DEFAULT_HIGHLIGHT_NAME,
    computed(() => (options().highlight ? matches().flatMap((match) => match.ranges) : NO_RANGES)),
    () => options().highlightOptions
  );

  const withEditor = <T>(fallback: T, action: (instance: DocxEditorInstance) => T): T => {
    const instance = untracked(editor);
    if (!instance) return fallback;
    writing = true;
    let result: T;
    try {
      result = zone.runOutsideAngular(() => action(instance));
    } finally {
      writing = false;
    }
    // A write reports through `change`; scan now too, so the signals hold the result at once.
    scan(instance, untracked(scanOptions));
    return result;
  };

  return {
    matches: matches.asReadonly(),
    keys: computed(() => [...new Set(matches().map((match) => match.key))], {
      equal: (a, b) => a.length === b.length && a.every((key, index) => key === b[index]),
    }),
    canReplace: computed(() => editable() && matches().length > 0),
    replaceAll: (values) =>
      withEditor(EMPTY_OUTCOME, (instance) =>
        replaceDocxKeywords(instance, values, untracked(scanOptions))
      ),
    replaceOne: (match, value) =>
      withEditor(false, (instance) => replaceDocxKeywordMatch(instance, match, value)),
    insert: (key) =>
      withEditor(false, (instance) => insertDocxKeyword(instance, key, untracked(scanOptions))),
    select: (match) =>
      withEditor(false, (instance) => {
        const first = match.ranges[0];
        const last = match.ranges[match.ranges.length - 1];
        if (!first || !last) return false;
        const range: HighlightRange =
          match.ranges.length === 1
            ? first
            : {
                blockId: first.blockId,
                start: first.start,
                length: last.start + last.length - first.start,
              };
        return instance.selectMatch(range).ok;
      }),
    refresh: () => refreshTick.update((tick) => tick + 1),
  };
}
