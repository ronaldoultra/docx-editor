// The comment draft of the review pane: open it at the selection, pin the selection while the
// user writes, save it with `addComment`, and release the pin when the draft closes.

import { DestroyRef, NgZone, inject, signal, untracked, type Signal } from '@angular/core';
import type { SelectionPin } from '@docx-editor.dev/core/contracts/editor';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import {
  localizeDisabledReason,
  type TFunction,
  type TranslationKey,
} from '@docx-editor.dev/core/i18n';
import { injectDocxEditorContext } from '../context';
import { injectTranslation } from '../i18n';
import { injectReviewRailRegistry } from './review-rail';

/** An open comment draft. @internal */
export interface ReviewPaneDraftState {
  /** Document-space Y of the selection, or `null` when it has no painted place. */
  readonly anchorY: number | null;
  /** The localized reason of the last refused save, or `null`. */
  readonly refusal: string | null;
}

/** The comment draft of one review pane. @internal */
export interface ReviewPaneDraft {
  /** The open draft, or `null`. */
  readonly state: Signal<ReviewPaneDraftState | null>;
  /** Add the comment. On a refusal the draft stays open with the reason. */
  save(text: string): void;
  /** Close the draft without a change to the document. */
  cancel(): void;
}

/**
 * Serve the Add comment requests of the enclosing root with a draft in the pane. Call it in
 * an injection context. The registration and the pin end when the caller is destroyed.
 *
 * @internal
 */
export function injectReviewPaneDraft(): ReviewPaneDraft {
  const context = injectDocxEditorContext();
  const translation = injectTranslation();
  const zone = inject(NgZone);
  const state = signal<ReviewPaneDraftState | null>(null);
  let pin: { readonly editor: DocxEditorInstance; readonly pin: SelectionPin } | null = null;

  const release = () => {
    if (pin) pin.editor.releaseSelection(pin.pin);
    pin = null;
  };
  const close = () => {
    release();
    state.set(null);
  };

  const open = () => {
    const editor = context ? untracked(context.editor) : null;
    if (!editor) return;
    release();
    // Read the place first: the pin does not move the selection, but it is the anchor.
    const placement = editor.getSelectionPlacement();
    const retained = editor.retainSelection();
    pin = retained ? { editor, pin: retained } : null;
    if (!editor.isReviewPaneOpen()) editor.exec({ type: 'toggleReviewPane' });
    zone.run(() => state.set({ anchorY: placement?.anchorY ?? null, refusal: null }));
  };

  const save = (text: string) => {
    const editor = context ? untracked(context.editor) : null;
    if (!editor || untracked(state) === null) return;
    // `addComment` anchors to the retained range, so the comment lands on the words that
    // were selected when the draft opened.
    const result = editor.addComment(text);
    if (result.ok) {
      close();
      return;
    }
    const refusal = commentRefusal(result.reason, untracked(translation.t));
    state.update((current) => (current ? { ...current, refusal } : current));
  };

  const cancel = () => {
    const editor = context ? untracked(context.editor) : null;
    close();
    editor?.focus();
  };

  const unregister = untracked(injectReviewRailRegistry()).registerCommentDraft(open);
  inject(DestroyRef).onDestroy(() => {
    unregister();
    release();
  });

  return { state: state.asReadonly(), save, cancel };
}

/**
 * The localized reason of a refused review write, or the generic refusal line `fallback`.
 *
 * @internal
 */
export function commentRefusal(
  reason: string | undefined,
  t: TFunction,
  fallback: TranslationKey = 'review.commentRefused'
): string {
  const localized = localizeDisabledReason(reason ?? null, t);
  return localized !== null && localized !== reason ? localized : t(fallback);
}
