import { computed, untracked, type Signal } from '@angular/core';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { injectDocxEditorContext } from './context';

/**
 * The caret position in the open document, read through {@link injectEditorCaret}.
 *
 * @public
 */
export interface EditorCaret {
  /** The paragraph, as `TextPosition.blockId` and `TextMatch.blockId` name it. */
  readonly blockId: string;
  /**
   * The same paragraph id as `blockId`, for `at` parameters that take `paragraphId`.
   *
   * @deprecated Use `blockId`.
   */
  readonly paragraphId: string;
  /** UTF-16 offset in the paragraph's model text. */
  readonly offset: number;
}

function caretOf(editor: DocxEditorInstance | null): EditorCaret | null {
  const head = editor?.surface?.state().selection.head;
  if (!head || typeof head.paragraphId !== 'string') return null;
  const offset = head.offset;
  if (typeof offset !== 'number' || !Number.isFinite(offset)) return null;
  return { blockId: head.paragraphId, paragraphId: head.paragraphId, offset };
}

function sameCaret(a: EditorCaret | null, b: EditorCaret | null): boolean {
  if (a === b) return true;
  if (!a || !b) return false;
  return a.blockId === b.blockId && a.offset === b.offset;
}

/**
 * The current caret position in the open document, or `null` outside a root or when the editor
 * has no selection head.
 *
 * Shares the root's single engine subscription and notifies consumers only when `blockId` or
 * `offset` changes. Call it in an injection context.
 *
 * @example
 * ```ts
 * readonly caret = injectEditorCaret();
 * ```
 *
 * @public
 */
export function injectEditorCaret(): Signal<EditorCaret | null> {
  const context = injectDocxEditorContext();
  return computed(
    () => {
      context?.revision();
      const editor = context?.editor() ?? null;
      return editor ? untracked(() => caretOf(editor)) : null;
    },
    { equal: sameCaret }
  );
}
