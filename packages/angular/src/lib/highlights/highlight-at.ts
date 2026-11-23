// The text highlight under the pointer: the Angular twin of the Vue `useHighlightAt`.

import { NgZone, effect, inject, signal, untracked, type Signal } from '@angular/core';
import type { HighlightHit, HighlightRange } from '@docx-editor.dev/core/contracts/editor';
import { hostDocumentOf, hostWindowOf, isElementNode } from '@docx-editor.dev/core/editor';
import { injectDocxEditor, injectDocxEditorContext } from '../context';

function sameHit(a: HighlightHit | null, b: HighlightHit | null): boolean {
  if (a === b) return true;
  if (!a || !b) return false;
  return (
    a.name === b.name &&
    a.index === b.index &&
    a.range === b.range &&
    a.active === b.active &&
    a.rect.left === b.rect.left &&
    a.rect.top === b.rect.top &&
    a.rect.width === b.rect.width &&
    a.rect.height === b.rect.height
  );
}

const NO_CONTENT: Signal<HTMLElement | null> = signal(null).asReadonly();

/**
 * The topmost text highlight under the pointer, or `null`. Give a set name to watch one set.
 * `name` can be a signal or a function that reads signals. `R` is your range type, so fields
 * that you added to your ranges come back typed on `range`. Call it in an injection context.
 *
 * @example
 * ```ts
 * readonly hit = injectHighlightAt<GlossaryRange>('glossary');
 * // this.hit()?.range.definition, at this.hit()?.rect
 * ```
 *
 * @public
 */
export function injectHighlightAt<R extends HighlightRange = HighlightRange>(
  name?: string | (() => string | undefined)
): Signal<HighlightHit<R> | null> {
  const editor = injectDocxEditor();
  const contentElement = injectDocxEditorContext()?.contentElement ?? NO_CONTENT;
  const zone = inject(NgZone);
  const hit = signal<HighlightHit<R> | null>(null);

  effect((onCleanup) => {
    const instance = editor();
    const setName = typeof name === 'function' ? name() : name;
    const content = contentElement();
    if (!instance) {
      untracked(() => hit.set(null));
      return;
    }
    // The document that the pages paint in. A pop-out window or an iframe can own it.
    const doc = hostDocumentOf(content);
    const view = hostWindowOf(content);
    let frame = 0;
    let point: { readonly x: number; readonly y: number } | null = null;
    const read = () => {
      frame = 0;
      const found = point
        ? (instance
            .getHighlightsAt<R>(point.x, point.y)
            .find((candidate) => setName === undefined || candidate.name === setName) ?? null)
        : null;
      if (!sameHit(untracked(hit), found)) zone.run(() => hit.set(found));
    };
    const schedule = () => {
      if (frame === 0) frame = view.requestAnimationFrame(read);
    };
    const onMove = (event: PointerEvent) => {
      // Only a pointer on a page: a menu, dialog, or tooltip over the text hides the mark.
      const target = event.target;
      const onPage = isElementNode(target) && target.closest('[data-page-index]') !== null;
      point = onPage ? { x: event.clientX, y: event.clientY } : null;
      schedule();
    };
    const onLeave = (event: PointerEvent) => {
      if (event.relatedTarget) return;
      point = null;
      schedule();
    };
    // The listeners only read the engine, so they stay outside the Angular zone.
    zone.runOutsideAngular(() => {
      doc.addEventListener('pointermove', onMove, { passive: true });
      doc.addEventListener('pointerout', onLeave, { passive: true });
      doc.addEventListener('scroll', schedule, { passive: true, capture: true });
    });
    const off = instance.on('change', schedule);
    onCleanup(() => {
      doc.removeEventListener('pointermove', onMove);
      doc.removeEventListener('pointerout', onLeave);
      doc.removeEventListener('scroll', schedule, { capture: true });
      off();
      if (frame !== 0) view.cancelAnimationFrame(frame);
    });
  });

  return hit.asReadonly();
}
