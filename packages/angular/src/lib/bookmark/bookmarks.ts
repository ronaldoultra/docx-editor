import { untracked, type Signal } from '@angular/core';
import type {
  BookmarkSummary,
  EditorCommand,
  EditorSnapshot,
  ExecResult,
} from '@docx-editor.dev/core/contracts/editor';
import { injectDocxEditor } from '../context';
import { injectEditorState } from '../editor-state';

/**
 * What {@link injectBookmarks} returns.
 *
 * @public
 */
export interface BookmarksState {
  /** Every bookmark, hidden ones included, in document order. The same array while unchanged. */
  readonly bookmarks: Signal<readonly BookmarkSummary[]>;
  /** True when the document accepts bookmark edits now. Go To works either way. */
  readonly isWritable: Signal<boolean>;
  /** Bookmark the selection under `name`. A bookmark with the same name moves. */
  insert(name: string): ExecResult;
  /** Delete the bookmark with this name. The text stays. */
  remove(name: string): ExecResult;
  /** Select the bookmark and scroll to it. */
  goTo(name: string): ExecResult;
  /**
   * Keep the first bookmark with this name and remove its copies. Collaborators that add one
   * name offline can leave copies. The selection does not move.
   */
  keepFirst(name: string): ExecResult;
}

const NOT_READY: ExecResult = { ok: false, code: 'unsupported', reason: 'editor is not ready' };
const NONE: readonly BookmarkSummary[] = Object.freeze([]);

/** True when two bookmark lists say the same. @internal */
export function sameBookmarks(
  a: readonly BookmarkSummary[],
  b: readonly BookmarkSummary[]
): boolean {
  return (
    a.length === b.length &&
    a.every(
      (bookmark, index) =>
        bookmark.name === b[index]!.name &&
        bookmark.order === b[index]!.order &&
        bookmark.story === b[index]!.story &&
        bookmark.empty === b[index]!.empty &&
        bookmark.atSelection === b[index]!.atSelection &&
        bookmark.duplicates === b[index]!.duplicates &&
        bookmark.hidden === b[index]!.hidden &&
        bookmark.place === b[index]!.place
    )
  );
}

/**
 * The bookmarks of the enclosing editor root, and the commands that change them. Call it in an
 * injection context.
 *
 * @public
 */
export function injectBookmarks(): BookmarksState {
  const editor = injectDocxEditor();
  const bookmarks = injectEditorState(
    (_snapshot: EditorSnapshot): readonly BookmarkSummary[] =>
      untracked(editor)?.query({ type: 'bookmarks' }) ?? NONE,
    sameBookmarks
  );
  // Asked on each change: the answer moves with the selection (a table of contents is
  // read-only) and with the editing mode.
  const isWritable = injectEditorState((snapshot: EditorSnapshot): boolean => {
    const instance = untracked(editor);
    return (
      snapshot.editable &&
      instance !== null &&
      instance.can({ type: 'insertBookmark', name: 'Bookmark' }).ok
    );
  });
  const run = (command: EditorCommand): ExecResult => {
    const instance = untracked(editor);
    return instance ? instance.exec(command) : NOT_READY;
  };
  return {
    bookmarks,
    isWritable,
    insert: (name) => run({ type: 'insertBookmark', name }),
    remove: (name) => run({ type: 'deleteBookmark', name }),
    goTo: (name) => run({ type: 'goToBookmark', name }),
    keepFirst: (name) => run({ type: 'keepFirstBookmark', name }),
  };
}
