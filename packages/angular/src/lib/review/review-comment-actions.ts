// The writes of a comment card: reply, edit, resolve, reopen, and delete. Each one is one
// engine call, and so one undo step. A refusal comes back as a localized line, and the card
// keeps the user's text.

import type { ExecResult } from '@docx-editor.dev/core/contracts/editor';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import type { TFunction } from '@docx-editor.dev/core/i18n';
import { commentRefusal } from './review-pane-draft';

/** What a comment card shows below its text. @internal */
export type CommentCardMode = 'idle' | 'reply' | 'edit' | 'delete';

/** The result of a card write: `null` when it landed, else the localized reason. @internal */
export type CommentCardWrite = string | null;

/** Reply to the thread. @internal */
export function replyToComment(
  editor: DocxEditorInstance,
  key: string,
  text: string,
  t: TFunction
): CommentCardWrite {
  const result = editor.replyToReviewItem(key, text);
  return result.ok ? null : commentRefusal(result.reason, t, 'review.replyRefused');
}

/**
 * Replace the comment text. `expectedText` is the text that the edit started from, so an edit
 * that arrived meanwhile refuses the write and the draft stays.
 *
 * @internal
 */
export function editComment(
  editor: DocxEditorInstance,
  key: string,
  text: string,
  expectedText: string,
  t: TFunction
): CommentCardWrite {
  const result = editor.setCommentText(key, text, { expectedText });
  return result.ok ? null : editRefusal(result, t);
}

/** Resolve or reopen the thread. @internal */
export function setCommentResolved(
  editor: DocxEditorInstance,
  key: string,
  resolved: boolean,
  t: TFunction
): CommentCardWrite {
  const result = editor.setCommentResolved(key, resolved);
  return result.ok ? null : commentRefusal(result.reason, t, 'review.actionRefused');
}

/** Delete the thread, its replies, and its range markers. @internal */
export function deleteComment(
  editor: DocxEditorInstance,
  key: string,
  t: TFunction
): CommentCardWrite {
  const result = editor.deleteReviewItem(key);
  return result.ok ? null : commentRefusal(result.reason, t, 'review.actionRefused');
}

/**
 * The localized reason of a refused edit. The engine refuses an edit of another author's
 * comment with `code: 'locked'`, and an edit whose base text changed with the reason
 * `comment-text-changed`.
 *
 * @internal
 */
export function editRefusal(result: Extract<ExecResult, { ok: false }>, t: TFunction): string {
  if (result.reason === 'comment-text-changed') return t('comments.editConflict');
  const localized = commentRefusal(result.reason, t, 'comments.editRefused');
  if (localized === t('comments.editRefused') && result.code === 'locked') {
    return t('comments.editPermission');
  }
  return localized;
}
