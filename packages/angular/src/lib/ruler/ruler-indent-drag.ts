import { computed, signal, untracked, type Signal } from '@angular/core';
import type { DocxEditorInstance, RulerIndent } from '@docx-editor.dev/core/editor';
import { injectDocxEditor } from '../context';
import { injectParagraphIndent } from '../paragraph/paragraph-indent';

/** What {@link injectRulerIndentDrag} returns. @internal */
export interface RulerIndentDrag {
  /** The indents that the ruler shows: the drag's, or the paragraph's, or `null`. */
  readonly indent: Signal<RulerIndent | null>;
  /** True when the engine can change the indents at the caret now. */
  readonly isEnabled: Signal<boolean>;
  /** Show new indents while the drag moves. Nothing changes in the document yet. */
  preview(next: RulerIndent): void;
  /** Apply the shown indents as one undo step, if the selection did not move. */
  commit(): void;
}

function selectionKey(editor: DocxEditorInstance | null): string {
  const selection = editor?.snapshot().selection ?? null;
  return selection ? JSON.stringify(selection) : '';
}

/**
 * An indent drag of the horizontal ruler: the drag shows its indents at once, and the release
 * applies them to the paragraphs at the caret as one undo step. When the selection moved during
 * the drag, the release applies nothing. Call it in an injection context.
 *
 * @internal
 */
export function injectRulerIndentDrag(): RulerIndentDrag {
  const editor = injectDocxEditor();
  const { indent: stored, isEnabled, apply } = injectParagraphIndent();
  const pending = signal<RulerIndent | null>(null);
  let anchor: string | null = null;
  const current = () => untracked(editor);
  return {
    indent: computed(() => {
      const shown = pending();
      if (shown) return shown;
      const value = stored();
      if (!value) return null;
      return {
        left: value.left,
        right: value.right,
        firstLine: value.firstLine,
        // A right-to-left paragraph puts its handles on the mirrored axis.
        ...(value.rtl ? { rtl: true } : {}),
      };
    }),
    isEnabled,
    preview: (next) => {
      if (anchor === null) anchor = selectionKey(current());
      pending.set(next);
    },
    commit: () => {
      const next = untracked(pending);
      const start = anchor;
      anchor = null;
      pending.set(null);
      if (!next) return;
      if (start !== null && start !== selectionKey(current())) return;
      apply({ left: next.left, right: next.right, firstLine: next.firstLine });
    },
  };
}
