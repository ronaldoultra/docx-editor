// Go To for bookmarks, with no UI. The Go to tab of the navigation pane uses it. Call it to
// drive a Go To UI of your own.
//
// The list is the `bookmarks` query, so it follows each change to the document, also a change
// from a collaborator. The list is read only while `enabled` is true, so a closed pane does not
// read the document at each keystroke. The jump is the `goToBookmark` command: it selects the
// bookmark text in the story that holds it and scrolls it into view, also in a read-only
// document.

import { computed, signal, untracked, type Signal } from '@angular/core';
import type {
  BookmarkSummary,
  EditorSnapshot,
  ExecResult,
} from '@docx-editor.dev/core/contracts/editor';
import {
  goToBookmarkRows,
  goToBookmarkTarget,
  type BookmarkSortOrder,
} from '@docx-editor.dev/core/editor';
import { sameBookmarks } from '../bookmark/bookmarks';
import { injectDocxEditor } from '../context';
import { injectEditorState } from '../editor-state';

/**
 * Why a Go To jump did not occur: no name was typed, no bookmark has the name, or the editor
 * refused the jump for a different reason.
 *
 * @public
 */
export type GoToBookmarkProblem = 'empty' | 'notFound' | 'failed';

/** How {@link injectGoToBookmark} behaves. @public */
export interface GoToBookmarkOptions {
  /**
   * Whether to read the bookmarks of the document. Defaults to `true`. Return `false` while
   * your UI is hidden: the list is then empty, and the document is not read at each change.
   */
  readonly enabled?: boolean;
}

/** What {@link injectGoToBookmark} returns. @public */
export interface GoToBookmarkState {
  /** The text in the name box. */
  readonly query: Signal<string>;
  /** Change the text. No row stays highlighted. */
  readonly setQuery: (query: string) => void;
  readonly sortBy: Signal<BookmarkSortOrder>;
  readonly setSortBy: (sortBy: BookmarkSortOrder) => void;
  /** True when the list shows hidden bookmarks (names that start with an underscore). */
  readonly showHidden: Signal<boolean>;
  readonly setShowHidden: (showHidden: boolean) => void;
  /** The bookmarks for the query. Names that start with the query come first. */
  readonly rows: Signal<readonly BookmarkSummary[]>;
  /** Every bookmark of the document, hidden ones too. Empty while disabled. */
  readonly bookmarks: Signal<readonly BookmarkSummary[]>;
  /**
   * The index in `rows` of the highlighted row, or -1. The highlight stays on its bookmark when
   * the rows move, and goes when that bookmark goes.
   */
  readonly activeIndex: Signal<number>;
  /** Move the highlight by `delta` rows. After an end, it starts again at the other end. */
  readonly move: (delta: number) => void;
  /** Highlight the row at `index` of `rows`, or no row with -1. */
  readonly setActiveIndex: (index: number) => void;
  /**
   * Jump to `name`. Without a name, jump to the highlighted row, to the bookmark with the typed
   * name, or to the first row. Returns the `goToBookmark` result, and sets `problem` when the
   * jump did not occur.
   */
  readonly go: (name?: string) => ExecResult;
  /** Why the last jump did not occur, or `null`. A new query clears it. */
  readonly problem: Signal<GoToBookmarkProblem | null>;
  /** The name of the last jump that did not occur, for a message. Empty when no name was typed. */
  readonly problemName: Signal<string>;
}

const NOT_READY: ExecResult = { ok: false, code: 'unsupported', reason: 'editor is not ready' };
const NONE: readonly BookmarkSummary[] = Object.freeze([]);

/**
 * Go To for bookmarks: filter by name, move through the rows, and jump. Call it in an injection
 * context. `options` can read signals.
 *
 * @public
 */
export function injectGoToBookmark(
  options: () => GoToBookmarkOptions = () => ({})
): GoToBookmarkState {
  const editor = injectDocxEditor();
  // `options` is read in the selector, so a change to `enabled` reads the list again.
  const bookmarks = injectEditorState((_snapshot: EditorSnapshot): readonly BookmarkSummary[] => {
    if (!(options().enabled ?? true)) return NONE;
    const instance = editor();
    return instance ? untracked(() => instance.query({ type: 'bookmarks' })) : NONE;
  }, sameBookmarks);
  const query = signal('');
  const sortBy = signal<BookmarkSortOrder>('name');
  const showHidden = signal(false);
  // The highlighted bookmark's name, not its index: rows move when a collaborator edits.
  const highlight = signal<string | null>(null);
  const problem = signal<GoToBookmarkProblem | null>(null);
  const problemName = signal('');

  const rows = computed(() =>
    goToBookmarkRows(bookmarks(), {
      query: query(),
      sortBy: sortBy(),
      showHidden: showHidden(),
    })
  );
  const activeIndex = computed(() => {
    const name = highlight();
    return name === null ? -1 : rows().findIndex((row) => row.name === name);
  });

  const reset = () => {
    highlight.set(null);
    problem.set(null);
  };

  const move = (delta: number) => {
    const list = untracked(rows);
    if (list.length === 0) return;
    const current = untracked(activeIndex);
    const from = current < 0 ? (delta > 0 ? -1 : 0) : current;
    highlight.set(list[(from + delta + list.length) % list.length]!.name);
  };

  const go = (name?: string): ExecResult => {
    const instance = untracked(editor);
    if (!instance) return NOT_READY;
    const list = untracked(rows);
    const typed = untracked(query);
    const target =
      name ??
      list[untracked(activeIndex)]?.name ??
      goToBookmarkTarget(untracked(bookmarks), typed, list)?.name;
    if (target === undefined || target.trim().length === 0) {
      const trimmed = typed.trim();
      problem.set(trimmed.length === 0 ? 'empty' : 'notFound');
      problemName.set(trimmed);
      return { ok: false, code: 'notFound', reason: 'no bookmark is named that' };
    }
    const result = instance.exec({ type: 'goToBookmark', name: target });
    problem.set(result.ok ? null : result.code === 'notFound' ? 'notFound' : 'failed');
    problemName.set(result.ok ? '' : target);
    return result;
  };

  return {
    query: query.asReadonly(),
    setQuery: (next) => {
      query.set(next);
      reset();
    },
    sortBy: sortBy.asReadonly(),
    setSortBy: (next) => {
      sortBy.set(next);
      reset();
    },
    showHidden: showHidden.asReadonly(),
    setShowHidden: (next) => {
      showHidden.set(next);
      reset();
    },
    rows,
    bookmarks,
    activeIndex,
    move,
    setActiveIndex: (index) => highlight.set(untracked(rows)[index]?.name ?? null),
    go,
    problem: problem.asReadonly(),
    problemName: problemName.asReadonly(),
  };
}
