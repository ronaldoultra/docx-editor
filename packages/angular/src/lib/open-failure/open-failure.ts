import { computed, isSignal, signal, type Signal } from '@angular/core';
import type {
  DocumentOpenFailure,
  DocumentOpenFailureReason,
  EditorSnapshot,
} from '@docx-editor.dev/core/contracts/editor';
import type { TFunction } from '@docx-editor.dev/core/i18n';
import { injectEditorState } from '../editor-state';
import { injectTranslation } from '../i18n';

const MESSAGE_KEYS = {
  damaged: 'openFailure.reasons.damaged',
  'not-docx': 'openFailure.reasons.notDocx',
  'too-large': 'openFailure.reasons.tooLarge',
  blocked: 'openFailure.reasons.blocked',
  unknown: 'openFailure.reasons.unknown',
} as const satisfies Record<DocumentOpenFailureReason, string>;

const selectOpenFailure = (snapshot: EditorSnapshot): DocumentOpenFailure | null =>
  snapshot.openFailure ?? null;

/**
 * Whether a `dismiss` argument names an older refusal. Anything that is not a failure, such as
 * the event of `(click)="dismiss($event)"`, means "the one on screen".
 */
function isStaleFailure(shown: unknown, current: DocumentOpenFailure | null): boolean {
  return typeof shown === 'object' && shown !== null && 'reason' in shown && shown !== current;
}

/**
 * The current refused open, with the packaged message and a way to dismiss it.
 *
 * @public
 */
export interface OpenFailureState {
  /** The refused open, or `null` when there is none or the user dismissed it. */
  readonly failure: Signal<DocumentOpenFailure | null>;
  /** The packaged, translated message for {@link OpenFailureState.failure}. */
  readonly message: Signal<string | null>;
  /**
   * Hide this refusal. A later refusal shows again, even for the same file. Give the failure
   * that your UI showed, such as from the close callback of a toast, so a late call cannot hide
   * a newer refusal. An event, or no argument, hides the refusal on screen.
   */
  dismiss(failure?: DocumentOpenFailure | Event): void;
}

/**
 * Options for {@link injectOpenFailure}.
 *
 * @public
 */
export interface OpenFailureOptions {
  /**
   * Your own translator, or a signal of it. Defaults to the active translations, also when the
   * signal holds `undefined`.
   */
  readonly t?: TFunction | Signal<TFunction | undefined>;
}

/**
 * Reads the document that the editor refused to open, for a host that shows it in its own UI,
 * such as a toast. Call it in an injection context inside a `docxEditorRoot`. Do not also
 * render `<docx-editor-open-failure>`, or the refusal shows twice.
 *
 * @example
 * ```ts
 * const { failure, message, dismiss } = injectOpenFailure();
 * effect(() => {
 *   const next = failure();
 *   if (next) toast(message(), { detail: next.code, onClose: () => dismiss(next) });
 * });
 * ```
 *
 * @public
 */
export function injectOpenFailure(options: OpenFailureOptions = {}): OpenFailureState {
  const current = injectEditorState(selectOpenFailure);
  const ambient = injectTranslation().t;
  const own = options.t;
  const translate = (): TFunction => (isSignal(own) ? own() : own) ?? ambient();
  // Each refusal is a new object, so the dismissed one, kept by reference, lets the next
  // refusal of the same file show again.
  const dismissed = signal<DocumentOpenFailure | null>(null);
  const failure = computed(() => {
    const value = current();
    return value !== null && value !== dismissed() ? value : null;
  });
  const message = computed(() => {
    const value = failure();
    return value ? translate()(MESSAGE_KEYS[value.reason]) : null;
  });
  return {
    failure,
    message,
    dismiss: (shown?: DocumentOpenFailure | Event) => {
      if (!isStaleFailure(shown, current())) dismissed.set(current());
    },
  };
}
