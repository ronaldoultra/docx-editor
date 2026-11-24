import { untracked, type Signal } from '@angular/core';
import type { ReviewAuthorInfo, RevisionAuthorStyle } from '@docx-editor.dev/core/editor';
import { injectDocxEditor } from '../context';
import { injectEditorState } from '../editor-state';

const EMPTY_AUTHORS: readonly ReviewAuthorInfo[] = [];

const sameStyle = (a: RevisionAuthorStyle | undefined, b: RevisionAuthorStyle | undefined) =>
  a === b ||
  (a !== undefined &&
    b !== undefined &&
    a.color === b.color &&
    a.background === b.background &&
    a.activeBackground === b.activeBackground &&
    a.spanClassName === b.spanClassName &&
    a.avatarUrl === b.avatarUrl);

const sameAuthors = (a: readonly ReviewAuthorInfo[], b: readonly ReviewAuthorInfo[]): boolean =>
  a === b ||
  (a.length === b.length &&
    a.every((info, index) => {
      const other = b[index]!;
      return (
        info.author === other.author &&
        info.slot === other.slot &&
        info.color === other.color &&
        sameStyle(info.style, other.style)
      );
    }));

/**
 * A read-only signal of the review authors of the document, in order of first appearance,
 * with the color that the review chrome draws each one in. It updates after each change
 * that the engine publishes, and it is empty outside a root. Call it in an injection context.
 *
 * @example
 * ```ts
 * readonly authors = injectReviewAuthors();
 * ```
 *
 * @public
 */
export function injectReviewAuthors(): Signal<readonly ReviewAuthorInfo[]> {
  const editor = injectDocxEditor();
  return injectEditorState(() => {
    const current = editor();
    return untracked(() => current?.getReviewAuthors() ?? EMPTY_AUTHORS);
  }, sameAuthors);
}
