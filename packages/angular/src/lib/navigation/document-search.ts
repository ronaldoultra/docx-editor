// The find half of the navigation pane, with no UI: a thin binding over the editor's shared
// search session (`createDocumentSearch`). Every `injectDocumentSearch` call and the packaged
// Find tab drive the same session, so state set here shows in the pane and back.

import { NgZone, computed, effect, inject, signal, untracked, type Signal } from '@angular/core';
import type { TextMatch } from '@docx-editor.dev/core/contracts/editor';
import {
  createDocumentSearch,
  type DocumentSearch,
  type DocumentSearchFindOptions,
  type DocumentSearchHighlight,
  type DocumentSearchState,
} from '@docx-editor.dev/core/editor';
import { injectDocxEditor } from '../context';

const IDLE_STATE: DocumentSearchState = Object.freeze({
  query: '',
  matchCase: false,
  wholeWord: false,
  matches: Object.freeze([]) as readonly TextMatch[],
  truncated: false,
  activeIndex: -1,
  activeMatch: null,
  isPending: false,
});

/** How {@link injectDocumentSearch} behaves. @public */
export interface DocumentSearchInjectOptions {
  /**
   * Which matches to mark: every match with the active one emphasized (`'all'`), only the
   * active match (`'active'`), or none (`'none'`). Default: `'all'`.
   */
  readonly highlight?: DocumentSearchHighlight;
}

/** What {@link injectDocumentSearch} returns. @public */
export interface DocumentSearchResult {
  /** The text in the search box. It changes at once when the user types. */
  readonly query: Signal<string>;
  /** Change the typed query. The search runs after a short debounce. */
  readonly setQuery: (query: string) => void;
  /**
   * Search now and return the matches. `selectFirst` selects the first match. `highlight`
   * keeps the results highlighted until `clear()`, also without a highlight request.
   */
  readonly find: (query: string, options?: DocumentSearchFindOptions) => readonly TextMatch[];
  readonly matchCase: Signal<boolean>;
  readonly setMatchCase: (value: boolean) => void;
  readonly wholeWord: Signal<boolean>;
  readonly setWholeWord: (value: boolean) => void;
  /** The matches of the last query that ran, in document order. */
  readonly matches: Signal<readonly TextMatch[]>;
  /** True when the search stopped at its limit with more matches after it. */
  readonly truncated: Signal<boolean>;
  /** The index of the current match, or `-1` before the first move. */
  readonly activeIndex: Signal<number>;
  /** The current match, or `null` before the first move. */
  readonly activeMatch: Signal<TextMatch | null>;
  /**
   * Select the match at `index` and show its page. Focus does not move, so a search box keeps
   * it. Returns `false` when no match has that index.
   */
  readonly goTo: (index: number) => boolean;
  /** Go to the next match. After the last match, go to the first. */
  readonly next: () => boolean;
  /** Go to the previous match. Before the first match, go to the last. */
  readonly previous: () => boolean;
  /** Remove the query and the results. The selection does not change. */
  readonly clear: () => void;
  /** True while a typed query waits for its debounce. */
  readonly isPending: Signal<boolean>;
}

/**
 * The shared search of the enclosing editor root, with no UI. The packaged Find tab uses the
 * same session, so state set here shows there. Call it in an injection context. `options` can
 * read signals.
 *
 * @public
 */
export function injectDocumentSearch(
  options: () => DocumentSearchInjectOptions = () => ({})
): DocumentSearchResult {
  const editor = injectDocxEditor();
  const zone = inject(NgZone);
  const state = signal<DocumentSearchState>(IDLE_STATE);
  const session = signal<DocumentSearch | null>(null);

  effect((onCleanup) => {
    const instance = editor();
    untracked(() => {
      const search = instance ? createDocumentSearch(instance) : null;
      session.set(search);
      state.set(search?.getState() ?? IDLE_STATE);
      if (!search) return;
      // The engine publishes from its debounce timer, which can run outside the zone.
      const off = search.subscribe(() => zone.run(() => state.set(search.getState())));
      onCleanup(off);
    });
  });

  // Ask for highlights for as long as this caller wants them.
  effect((onCleanup) => {
    const search = session();
    const mode = options().highlight ?? 'all';
    if (!search || mode === 'none') return;
    onCleanup(untracked(() => search.showHighlights(mode)));
  });

  const run = <T>(fallback: T, action: (search: DocumentSearch) => T): T => {
    const search = untracked(session);
    return search ? action(search) : fallback;
  };

  return {
    query: computed(() => state().query),
    setQuery: (query) => run(undefined, (search) => search.setQuery(query)),
    find: (query, findOptions) =>
      run(IDLE_STATE.matches, (search) => search.find(query, findOptions)),
    matchCase: computed(() => state().matchCase),
    setMatchCase: (value) => run(undefined, (search) => search.setMatchCase(value)),
    wholeWord: computed(() => state().wholeWord),
    setWholeWord: (value) => run(undefined, (search) => search.setWholeWord(value)),
    matches: computed(() => state().matches),
    truncated: computed(() => state().truncated),
    activeIndex: computed(() => state().activeIndex),
    activeMatch: computed(() => state().activeMatch),
    goTo: (index) => run(false, (search) => search.goTo(index)),
    next: () => run(false, (search) => search.next()),
    previous: () => run(false, (search) => search.previous()),
    clear: () => run(undefined, (search) => search.clear()),
    isPending: computed(() => state().isPending),
  };
}
