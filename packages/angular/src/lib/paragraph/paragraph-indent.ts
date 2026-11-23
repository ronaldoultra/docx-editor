import { computed, untracked, type Signal } from '@angular/core';
import type { EditorSnapshot, IndentFormatting } from '@docx-editor.dev/core/contracts/editor';
import { injectDocxEditor } from '../context';
import { injectEditorCommand } from '../editor-command';
import { injectEditorState } from '../editor-state';

/**
 * A change of the paragraph indents, in twips. An omitted field keeps its value, and `null`
 * removes the direct value.
 *
 * @public
 */
export interface IndentUpdate {
  readonly left?: number | null;
  readonly right?: number | null;
  readonly firstLine?: number | null;
}

/**
 * What {@link injectParagraphIndent} returns.
 *
 * @public
 */
export interface ParagraphIndentState {
  /** The indents of the paragraphs at the caret, or `null` without a selection. */
  readonly indent: Signal<IndentFormatting | null>;
  /** True when the engine can change the indents at the caret now. */
  readonly isEnabled: Signal<boolean>;
  /** Change the indents as one undo step. Returns `false` when the engine refuses it. */
  apply(update: IndentUpdate): boolean;
}

const selectIndent = (snapshot: EditorSnapshot): IndentFormatting | null =>
  snapshot.formatting?.indent ?? null;
const selectEditable = (snapshot: EditorSnapshot): boolean => snapshot.editable;
const SET_INDENT_PROBE = { type: 'setIndent', left: 0 } as const;

/**
 * The paragraph indents at the caret of the enclosing editor root, and the command that
 * changes them. Call it in an injection context.
 *
 * @public
 */
export function injectParagraphIndent(): ParagraphIndentState {
  const editor = injectDocxEditor();
  const indent = injectEditorState(selectIndent);
  const editable = injectEditorState(selectEditable);
  // A content lock can refuse indents, so the answer comes from the command state, which reads
  // `can` again on each snapshot.
  const command = injectEditorCommand(SET_INDENT_PROBE);
  const isEnabled = computed(() => editable() && command.isEnabled());
  return {
    indent,
    isEnabled,
    apply: (update) => {
      const instance = untracked(editor);
      if (!instance) return false;
      return instance.exec({
        ...(update.left !== undefined ? { left: update.left } : {}),
        ...(update.right !== undefined ? { right: update.right } : {}),
        ...(update.firstLine !== undefined ? { firstLine: update.firstLine } : {}),
        type: 'setIndent',
      }).ok;
    },
  };
}
