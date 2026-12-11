// Serve Add comment requests from the host's own comment UI.
//
// The `review.addComment` control runs no engine command: a comment needs its text first, and
// the text comes from a draft that chrome owns. The engine enables the control only while some
// chrome is registered to open that draft. A review column registers through
// `ReviewRailContext`; a host that renders its own comment UI registers with this function.

import { DestroyRef, effect, inject } from '@angular/core';
import { injectDocxEditor } from '../context';

/**
 * Open the host's own comment draft when the `review.addComment` control is pressed.
 *
 * While the calling component lives and `handler` is set, the control is enabled (subject to
 * the engine's other rules: the review module, the editing mode, and a selection). Without any
 * registration the control is disabled, because nothing could open the draft. The most recent
 * registration receives each request. The registration lasts while the calling component
 * lives. Passing `null` registers nothing. To stop serving requests, destroy the component, for
 * example with `@if` while your comment UI cannot open a draft.
 *
 * The handler takes no arguments. Read the selection with `editor.getSelectionPlacement()`, and
 * pin it with `editor.retainSelection()` while the draft is open. Call it in an injection
 * context.
 *
 * @example
 * ```ts
 * readonly drafting = signal(false);
 * readonly addComment = injectEditorCommand('review.addComment');
 * constructor() {
 *   injectCommentDraftRequest(() => this.drafting.set(true));
 * }
 * // Bind `addComment.isEnabled()` to the button, and call `addComment.execute()` on click.
 * ```
 *
 * @public
 */
export function injectCommentDraftRequest(handler: (() => void) | null | undefined): void {
  const editor = injectDocxEditor();
  if (typeof handler !== 'function') return;
  let release: (() => void) | undefined;
  const stop = () => {
    release?.();
    release = undefined;
  };
  const watcher = effect(() => {
    const instance = editor();
    stop();
    if (instance) release = instance.setCommentDraftChrome({ onRequest: handler });
  });
  inject(DestroyRef).onDestroy(() => {
    watcher.destroy();
    stop();
  });
}
