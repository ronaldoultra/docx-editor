// Keyword placeholders of the enclosing editor root as signals, with no UI. The scan and every
// write run outside the Angular zone; only the signal updates enter it.

import {
  NgZone,
  computed,
  effect,
  inject,
  signal,
  untracked,
  type Signal,
  type WritableSignal,
} from '@angular/core';
import type { HighlightOptions, HighlightRange } from '@docx-editor.dev/core/contracts/editor';
import { acceptedTextRanges, type DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { injectDocxEditor } from '../context';
import { injectEditorState } from '../editor-state';
import { injectHighlights } from '../highlights/highlights';
import {
  findDocxKeywords,
  insertDocxKeyword,
  replaceDocxKeywordMatch,
  replaceDocxKeywords,
  type DocxKeywordApplied,
  type DocxKeywordMatch,
  type DocxKeywordOptions,
  type DocxKeywordReplaceOutcome,
  type DocxKeywordValues,
} from './keyword-replace';
import {
  mapDocxKeywordsApplied,
  restoreDocxKeywords,
  type DocxKeywordRestoreOutcome,
} from './keyword-restore';

/** The highlight set name of {@link injectDocxKeywords} when `highlightName` is omitted. */
const DEFAULT_HIGHLIGHT_NAME = 'docx-keywords';

const NO_MATCHES: readonly DocxKeywordMatch[] = Object.freeze([]);
const NO_RANGES: readonly HighlightRange[] = Object.freeze([]);
const NO_APPLIED: readonly DocxKeywordApplied[] = Object.freeze([]);

/** A value of the applied record that the document holds, with its model ranges. */
interface AppliedSpan {
  readonly entry: DocxKeywordApplied;
  readonly ranges: readonly HighlightRange[];
}

const NO_SPANS: readonly AppliedSpan[] = Object.freeze([]);

function sameSpans(a: readonly AppliedSpan[], b: readonly AppliedSpan[]): boolean {
  if (a.length !== b.length) return false;
  return a.every((span, index) => {
    const other = b[index]!;
    return (
      span.entry === other.entry ||
      (span.entry.blockId === other.entry.blockId &&
        span.entry.start === other.entry.start &&
        span.entry.value === other.entry.value &&
        span.ranges.length === other.ranges.length &&
        span.ranges.every(
          (range, at) =>
            range.start === other.ranges[at]!.start && range.length === other.ranges[at]!.length
        ))
    );
  });
}

/**
 * What the document shows: `keys` while it holds placeholders, and `values` while it holds at
 * least one value of the last replacement that a restore can put back.
 *
 * @public
 */
export type DocxKeywordsMode = 'keys' | 'values';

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
  /**
   * The record of the last replacement, for a record that must outlive this injection
   * context, such as a pane that closes and opens again. Default: a record of this call.
   */
  readonly applied?: WritableSignal<readonly DocxKeywordApplied[]>;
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
  /**
   * The values of the last replacement that the document still holds, mapped to the current
   * text, in document order. A value that the user changed or a restore removed is not here.
   */
  readonly applied: Signal<readonly DocxKeywordApplied[]>;
  /** `values` while `applied` is not empty, and `keys` otherwise. */
  readonly mode: Signal<DocxKeywordsMode>;
  /** Put back the placeholder of each value in `applied`, in one undo step. */
  readonly restoreAll: () => DocxKeywordRestoreOutcome;
  /** Select a value of `applied` and show its page. Returns `false` when it is gone. */
  readonly selectApplied: (entry: DocxKeywordApplied) => boolean;
  /** Scan the document again, for a change that the editor does not report. */
  readonly refresh: () => void;
}

const EMPTY_OUTCOME: DocxKeywordReplaceOutcome = Object.freeze({
  replaced: 0,
  skipped: 0,
  missingKeys: Object.freeze([]) as readonly string[],
  refused: Object.freeze([]) as DocxKeywordReplaceOutcome['refused'],
  applied: NO_APPLIED,
});

const EMPTY_RESTORE: DocxKeywordRestoreOutcome = Object.freeze({
  restored: 0,
  skipped: 0,
  refused: Object.freeze([]) as DocxKeywordRestoreOutcome['refused'],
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

/** Select the text from the first to the last of `ranges`, which a tracked deletion splits. */
function selectRanges(instance: DocxEditorInstance, ranges: readonly HighlightRange[]): boolean {
  const first = ranges[0];
  const last = ranges[ranges.length - 1];
  if (!first || !last) return false;
  const range: HighlightRange =
    ranges.length === 1
      ? first
      : {
          blockId: first.blockId,
          start: first.start,
          length: last.start + last.length - first.start,
        };
  return instance.selectMatch(range).ok;
}

/**
 * The keyword placeholders, such as `{{ person }}`, of the enclosing editor root, with no UI.
 * Call it in an injection context. `options` can read signals.
 *
 * `matches` and `keys` update after each document change. With `highlight: true`, the
 * placeholders are marked on the pages until the injection context is destroyed.
 *
 * `replaceAll` keeps a record of the values it wrote, and the record follows later edits.
 * `mode` reads `values` while the document holds one of them, and `restoreAll` puts their
 * placeholders back. Undo, redo, and a new document update `mode` on their own.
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
  const ownRecord = signal<readonly DocxKeywordApplied[]>(NO_APPLIED);
  const record = computed(() => options().applied ?? ownRecord);
  const valueSpans = signal<readonly AppliedSpan[]>(NO_SPANS, { equal: sameSpans });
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
    const target = untracked(record);
    const stored = untracked(target);
    const paragraphs = new Map<string, ReturnType<DocxEditorInstance['getParagraphText']>>();
    const paragraphOf = (blockId: string) => {
      if (!paragraphs.has(blockId)) paragraphs.set(blockId, instance.getParagraphText(blockId));
      return paragraphs.get(blockId);
    };
    const [found, mapped] = zone.runOutsideAngular(
      () =>
        [
          findDocxKeywords(instance, scanWith),
          mapDocxKeywordsApplied(stored, (blockId) => paragraphOf(blockId)?.acceptedText),
        ] as const
    );
    if (stored.length > 0 && [...paragraphs.values()].every((paragraph) => !paragraph)) {
      // No entry has a paragraph: the record belongs to another document.
      zone.run(() => {
        matches.set(found);
        clearRecord();
      });
      return;
    }
    const values: AppliedSpan[] = [];
    for (const { entry, state } of mapped) {
      if (state !== 'value') continue;
      const paragraph = paragraphOf(entry.blockId)!;
      const ranges = acceptedTextRanges(paragraph, entry.start, entry.start + entry.value.length);
      values.push({ entry, ranges });
    }
    zone.run(() => {
      matches.set(found);
      // Keep the mapped offsets, so the next change maps from this text.
      if (mapped.some(({ entry }, index) => entry !== stored[index])) {
        target.set(mapped.map(({ entry }) => entry));
      }
      valueSpans.set(values.length === 0 ? NO_SPANS : values);
    });
  };

  function clearRecord(): void {
    zone.run(() => {
      untracked(record).set(NO_APPLIED);
      valueSpans.set(NO_SPANS);
    });
  }

  effect((onCleanup) => {
    const instance = editor();
    const scanWith = scanOptions();
    record();
    refreshTick();
    untracked(() => {
      if (!instance) {
        matches.set(NO_MATCHES);
        valueSpans.set(NO_SPANS);
        return;
      }
      scan(instance, scanWith);
      const off = zone.runOutsideAngular(() =>
        instance.on('change', (change) => {
          // A new document: the record belongs to the one before.
          if (change.source === 'load') clearRecord();
          if (!writing) scan(instance, scanWith);
        })
      );
      onCleanup(off);
    });
  });

  injectHighlights(
    () => options().highlightName ?? DEFAULT_HIGHLIGHT_NAME,
    computed(() => {
      if (!options().highlight) return NO_RANGES;
      // The values mode marks the values; the keys mode marks the placeholders.
      const spans = valueSpans();
      return spans.length > 0
        ? spans.flatMap((span) => span.ranges)
        : matches().flatMap((match) => match.ranges);
    }),
    () => options().highlightOptions
  );

  const applied = computed<readonly DocxKeywordApplied[]>(() => {
    const spans = valueSpans();
    return spans.length === 0 ? NO_APPLIED : spans.map((span) => span.entry);
  });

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
    applied,
    mode: computed(() => (applied().length > 0 ? 'values' : 'keys')),
    replaceAll: (values) =>
      withEditor(EMPTY_OUTCOME, (instance) => {
        const outcome = replaceDocxKeywords(instance, values, untracked(scanOptions));
        // An empty outcome keeps the record, so an undo of a restore still finds its values.
        if (outcome.applied.length > 0) zone.run(() => untracked(record).set(outcome.applied));
        return outcome;
      }),
    restoreAll: () =>
      withEditor(EMPTY_RESTORE, (instance) =>
        restoreDocxKeywords(
          instance,
          untracked(() => record()())
        )
      ),
    replaceOne: (match, value) =>
      withEditor(false, (instance) => replaceDocxKeywordMatch(instance, match, value)),
    insert: (key) =>
      withEditor(false, (instance) => insertDocxKeyword(instance, key, untracked(scanOptions))),
    select: (match) => withEditor(false, (instance) => selectRanges(instance, match.ranges)),
    selectApplied: (entry) =>
      withEditor(false, (instance) => {
        const span = untracked(valueSpans).find(
          (candidate) =>
            candidate.entry === entry ||
            (candidate.entry.blockId === entry.blockId && candidate.entry.start === entry.start)
        );
        return span ? selectRanges(instance, span.ranges) : false;
      }),
    refresh: () => refreshTick.update((tick) => tick + 1),
  };
}
