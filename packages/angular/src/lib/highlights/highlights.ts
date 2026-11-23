// Text highlight sets with no UI: the Angular twin of the Vue `useHighlights`.
//
// A function source runs again after document changes: at once when a document loads, and
// after edits once typing pauses (at most one second while edits keep arriving). A fixed array,
// or a signal that holds one, applies again only after a refresh or recovery, which remove every
// set. Between runs, the engine keeps each mark on its text through edits.

import {
  DestroyRef,
  NgZone,
  computed,
  effect,
  inject,
  isSignal,
  signal,
  untracked,
  type Signal,
} from '@angular/core';
import type {
  Editor,
  HighlightOptions,
  HighlightRange,
  HighlightResult,
} from '@docx-editor.dev/core/contracts/editor';
import {
  HIGHLIGHT_REFRESH_MS,
  hostTimers,
  type HighlightSource,
} from '@docx-editor.dev/core/editor';
import { injectDocxEditor, injectDocxEditorContext } from '../context';

/** Longest a function source waits while changes keep arriving, such as remote typing. */
const HIGHLIGHT_REFRESH_MAX_WAIT_MS = 1000;

const EMPTY_RESULT: HighlightResult = Object.freeze({ applied: 0, unavailable: 0 });

/**
 * The value of the signal that {@link injectHighlights} returns: the counts of the last
 * application, and `refresh` to run the source again.
 *
 * @public
 */
export interface HighlightsState extends HighlightResult {
  /**
   * Run the source again, for changes that signals and the editor cannot see: a word added to a
   * plain dictionary object, the caret leaving the word being typed, or an asynchronous result
   * that arrives in a cache that is not a signal. An array source applies again.
   *
   * A run that waits for typing to pause is replaced by this one. The function keeps the same
   * identity across updates, and does nothing after the injection context is destroyed.
   */
  readonly refresh: () => void;
}

/**
 * The ranges of {@link injectHighlights}: an array, a function of the editor, or a signal that
 * holds one of the two. A function of the editor runs again after document changes, and reads
 * signals, so the set applies again when they change.
 *
 * @public
 */
export type HighlightsSource = HighlightSource | Signal<HighlightSource>;

/**
 * Mark text ranges as the named set while the injection context is active. Call it in an
 * injection context.
 *
 * `name` and `options` can be signals or functions that read signals. Use a unique `name` for
 * each call: two calls with the same name replace the ranges of each other. For state that is
 * not a signal, call `refresh()` on the returned value.
 *
 * @example
 * ```ts
 * readonly glossary = injectHighlights(
 *   'glossary',
 *   (editor) => editor.findMatches(this.terms(), { wholeWord: true }).flat(),
 *   () => ({ className: 'glossary-term' })
 * );
 * // this.glossary().applied; this.glossary().refresh() runs the source again.
 * ```
 *
 * @public
 */
export function injectHighlights(
  name: string | (() => string),
  source: HighlightsSource,
  options?: HighlightOptions | (() => HighlightOptions | undefined)
): Signal<HighlightsState> {
  const editor = injectDocxEditor();
  const context = injectDocxEditorContext();
  const zone = inject(NgZone);
  const result = signal(EMPTY_RESULT);
  // Bumped after document changes, so a function source runs again.
  const documentTick = signal(0);
  // Bumped after a refresh or recovery, and by `refresh()`, so any source applies again.
  const refreshTick = signal(0);
  let destroyed = false;
  let owned: { readonly editor: Editor; readonly name: string } | null = null;
  // The last application, counted again when background layout adds pages.
  let last: {
    readonly editor: Editor;
    readonly name: string;
    readonly ranges: readonly HighlightRange[];
    readonly options: HighlightOptions | undefined;
  } | null = null;
  const report = (applied: HighlightResult) => {
    const current = untracked(result);
    if (applied.applied !== current.applied || applied.unavailable !== current.unavailable) {
      result.set(applied);
    }
  };
  // Drops a run that waits for typing to pause. `refresh()` replaces it.
  let cancelPending = () => {};

  const readName = (): string => (typeof name === 'function' ? name() : name);

  // A FUNCTION source runs again after document changes. A fixed array, or a signal that holds
  // one, does not. The engine compares each range with the text it first covered, so a source
  // that sets the same ranges again never moves a mark.
  const resolveRanges = (instance: Editor): readonly HighlightRange[] => {
    let value: unknown = isSignal(source) ? source() : source;
    if (typeof value === 'function') {
      documentTick();
      value = (value as (editor: Editor) => unknown)(instance);
    }
    return value as readonly HighlightRange[];
  };
  // Read each field, so options that change one field apply again.
  const resolveOptions = (): HighlightOptions | undefined => {
    const value = typeof options === 'function' ? options() : options;
    if (!value) return undefined;
    const { color, activeColor, activeIndex, className, priority, kind } = value;
    return { color, activeColor, activeIndex, className, priority, kind };
  };

  effect(() => {
    const instance = editor();
    refreshTick();
    const next = instance
      ? {
          editor: instance,
          name: readName(),
          ranges: resolveRanges(instance),
          options: resolveOptions(),
        }
      : null;
    untracked(() => {
      // Clear only when the set itself goes away. A new application replaces the set in place,
      // which keeps its stacking position among sets of equal priority.
      if (owned && (owned.editor !== next?.editor || owned.name !== next?.name)) {
        owned.editor.clearHighlights(owned.name);
        owned = null;
      }
      if (!next) {
        last = null;
        result.set(EMPTY_RESULT);
        return;
      }
      owned = { editor: next.editor, name: next.name };
      last = next;
      report(next.editor.setHighlights(next.name, next.ranges, next.options));
    });
  });

  effect((onCleanup) => {
    const instance = editor();
    if (!instance) return;
    untracked(() => {
      // The editor's own window: a pop-out keeps its timers running while the opener is hidden.
      const timers = hostTimers(() => context?.contentElement() ?? null);
      let timer: number | undefined;
      const cancel = () => {
        timers.clearTimeout(timer);
        timer = undefined;
      };
      let firstAt = 0;
      // A refresh ends the burst too, so the next edit waits the full delay again.
      const drop = () => {
        cancel();
        firstAt = 0;
      };
      cancelPending = drop;
      const bump = () => {
        timer = undefined;
        firstAt = 0;
        zone.run(() => documentTick.update((tick) => tick + 1));
      };
      // A large document lays out in the background after it opens, and a range that layout
      // has not reached counts as unavailable: count the same ranges again as pages arrive.
      let pageTotal = -1;
      let recountTimer: number | undefined;
      const offPages = instance.on('selectionChange', (snapshot) => {
        if (snapshot.page.total === pageTotal) return;
        pageTotal = snapshot.page.total;
        if (untracked(result).unavailable === 0 || recountTimer !== undefined) return;
        recountTimer = timers.setTimeout(() => {
          recountTimer = undefined;
          const current = last;
          if (!current || current.editor !== instance || untracked(result).unavailable === 0) {
            return;
          }
          zone.run(() =>
            report(instance.setHighlights(current.name, current.ranges, current.options))
          );
        }, 0);
      });
      const off = instance.on('change', (change) => {
        cancel();
        if (change.source === 'refresh' || change.source === 'recovery') {
          // A refresh removes every set. Ranges of the same document apply again.
          zone.run(() => refreshTick.update((tick) => tick + 1));
        } else if (change.source === 'load') {
          // A new document's paragraphs are not the ones that fixed ranges name: report them
          // gone. Never call a function source here, because it needs the editor.
          const ranges = isSignal(source) ? untracked(source) : source;
          if (Array.isArray(ranges)) {
            zone.run(() => result.set({ applied: 0, unavailable: ranges.length }));
          }
        }
        // A loaded or replaced document runs at once. Edits are batched, with a cap on the wait
        // while changes keep arriving.
        if (change.source) {
          bump();
          return;
        }
        const now = Date.now();
        if (firstAt === 0) firstAt = now;
        timer = timers.setTimeout(
          bump,
          Math.max(
            0,
            Math.min(HIGHLIGHT_REFRESH_MS, HIGHLIGHT_REFRESH_MAX_WAIT_MS - (now - firstAt))
          )
        );
      });
      onCleanup(() => {
        off();
        offPages();
        timers.clearTimeout(recountTimer);
        cancel();
        if (cancelPending === drop) cancelPending = () => {};
      });
    });
  });

  inject(DestroyRef).onDestroy(() => {
    destroyed = true;
    const set = owned;
    owned = null;
    last = null;
    set?.editor.clearHighlights(set.name);
  });

  // A run that waits for typing to pause is dropped, so an edit and a refresh run the source
  // once.
  const refresh = () => {
    if (destroyed) return;
    cancelPending();
    refreshTick.update((tick) => tick + 1);
  };
  return computed(() => ({ ...result(), refresh }));
}
