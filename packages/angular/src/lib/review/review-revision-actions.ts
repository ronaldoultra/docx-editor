// The writes of a revision card: accept and reject. Each one is one engine call, and so one
// undo step. A refusal comes back as a localized line.

import type { ExecResult } from '@docx-editor.dev/core/contracts/editor';
import { reviewCodeOfRefusal } from '@docx-editor.dev/core';
import type { DocxEditorInstance, ReviewDiagnosticCode } from '@docx-editor.dev/core/editor';
import type { TFunction, TranslationKey } from '@docx-editor.dev/core/i18n';
import type { CommentCardWrite } from './review-comment-actions';
import { commentRefusal } from './review-pane-draft';

/** The localized line of each review refusal code. */
const REVIEW_REFUSALS: Readonly<Record<ReviewDiagnosticCode, TranslationKey>> = {
  'review.revision-unsupported': 'review.refusedUnsupported',
  'review.incomplete-group': 'review.refusedIncompleteGroup',
  'review.retained-structure': 'review.refusedRetainedStructure',
  'review.locked-content': 'review.refusedLockedContent',
  'review.bound-content': 'review.refusedBoundContent',
  'review.stale-revision': 'review.refusedStale',
};

/** Accept or reject the tracked change. @internal */
export function decideRevision(
  editor: DocxEditorInstance,
  key: string,
  action: 'accept' | 'reject',
  t: TFunction
): CommentCardWrite {
  const result = action === 'accept' ? editor.acceptReviewItem(key) : editor.rejectReviewItem(key);
  return result.ok ? null : revisionRefusal(result, t);
}

/**
 * The localized reason of a refused accept or reject: the line of its review code, else the
 * engine reason when it has a translation, else the generic refusal line.
 *
 * @internal
 */
export function revisionRefusal(result: Extract<ExecResult, { ok: false }>, t: TFunction): string {
  const code = reviewCodeOfRefusal(result.reason);
  if (code !== null && Object.hasOwn(REVIEW_REFUSALS, code)) return t(REVIEW_REFUSALS[code]);
  return commentRefusal(result.reason, t, 'review.actionRefused');
}
