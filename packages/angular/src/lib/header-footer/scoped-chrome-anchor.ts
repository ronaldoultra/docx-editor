import {
  DestroyRef,
  NgZone,
  computed,
  effect,
  inject,
  signal,
  untracked,
  type Signal,
} from '@angular/core';
import { hostWindowOf, storyLabelTop } from '@docx-editor.dev/core/editor';

/**
 * Where scoped chrome sits relative to its story: before it, after it, or on its label.
 *
 * @public
 */
export type ScopedChromeAnchorPlacement = 'before' | 'after' | 'story-label';

/** @internal */
export type ScopedChromePlacement = ScopedChromeAnchorPlacement;

/** The placement of scoped chrome. Each value is a CSS string. */
interface ScopedChromeStyle {
  readonly position?: 'absolute' | 'fixed';
  readonly left?: string;
  readonly top?: string;
  readonly width?: string;
  readonly maxWidth?: string;
  readonly visibility: 'hidden' | 'visible';
}

const HIDDEN: ScopedChromeStyle = { visibility: 'hidden' };

const px = (value: number): string => `${Math.round(value * 100) / 100}px`;

function sameStyle(a: ScopedChromeStyle, b: ScopedChromeStyle): boolean {
  return (
    a.position === b.position &&
    a.left === b.left &&
    a.top === b.top &&
    a.width === b.width &&
    a.maxWidth === b.maxWidth &&
    a.visibility === b.visibility
  );
}

/**
 * Attach contextual chrome to a painted story, such as the open header, instead of the top of
 * the viewport. `chrome` is the chrome element while it shows. `findAnchor` finds the story in
 * the scroll container. The signal is the style map to bind with `[style]` on the chrome. It
 * stays hidden until the story is in the DOM. Call it in an injection context.
 *
 * @public
 */
export function injectScopedChromeAnchor(
  chrome: Signal<HTMLElement | undefined>,
  findAnchor: (viewport: HTMLElement) => HTMLElement | null,
  placement: ScopedChromeAnchorPlacement
): Signal<Readonly<Record<string, string>>> {
  const zone = inject(NgZone);
  const style = signal<ScopedChromeStyle>(HIDDEN);
  const place = (next: ScopedChromeStyle): void => {
    // Frames, scrolls, and repaints call this often. Most of them move nothing.
    if (sameStyle(untracked(style), next)) return;
    zone.run(() => style.set(next));
  };

  effect((onCleanup) => {
    const element = chrome();
    const containingViewport = element?.closest<HTMLElement>('.docx-editor__scroll-container');
    const viewport =
      containingViewport ??
      element?.parentElement?.querySelector<HTMLElement>('.docx-editor__scroll-container');
    if (!element || !viewport) {
      place(HIDDEN);
      return;
    }
    // The viewport's own window: a pop-out window can own the editor.
    const win = hostWindowOf(viewport);
    const attachedInsideViewport = containingViewport === viewport;
    let frame = 0;
    let observedAnchor: HTMLElement | null = null;

    const update = (): void => {
      frame = 0;
      const anchor = findAnchor(viewport);
      if (anchor !== observedAnchor) {
        resizeObserver?.disconnect();
        resizeObserver?.observe(viewport);
        resizeObserver?.observe(element);
        if (anchor) resizeObserver?.observe(anchor);
        observedAnchor = anchor;
      }
      if (!anchor || !anchor.isConnected) {
        place(HIDDEN);
        return;
      }
      const rect = anchor.getBoundingClientRect();
      const label = placement === 'story-label';
      const chromeHeight = label ? Math.max(element.offsetHeight, 28) : element.offsetHeight;
      const clearance = label ? 6 : 4;
      // A story label goes above its story, or below it when the sheet has no room above.
      const anchorTop =
        placement === 'after'
          ? rect.bottom + 6
          : label
            ? storyLabelTop(
                rect,
                anchor.closest('.docx-page')?.getBoundingClientRect().top,
                chromeHeight,
                clearance
              )
            : rect.top - chromeHeight - clearance;
      let left = rect.left;
      let top = anchorTop;
      if (attachedInsideViewport) {
        // Absolute children resolve against the padding edge, so a scrollbar gutter counts.
        const box = viewport.getBoundingClientRect();
        left = rect.left - box.left - viewport.clientLeft + viewport.scrollLeft;
        top = anchorTop - box.top - viewport.clientTop + viewport.scrollTop;
      }
      const edgeLeft = attachedInsideViewport ? viewport.scrollLeft + 8 : 8;
      const edgeTop = attachedInsideViewport ? viewport.scrollTop + 8 : 8;
      const span = label
        ? { width: px(Math.max(240, Math.min(rect.width, viewport.clientWidth - 16))) }
        : { maxWidth: px(Math.max(240, Math.min(rect.width - 16, viewport.clientWidth - 16))) };
      place({
        position: attachedInsideViewport ? 'absolute' : 'fixed',
        left: px(label ? left : Math.max(edgeLeft, left + 8)),
        top: px(label ? top : Math.max(edgeTop, top)),
        ...span,
        visibility: 'visible',
      });
    };

    const schedule = (): void => {
      if (frame) return;
      frame = win.requestAnimationFrame(update);
    };

    const resizeObserver =
      typeof win.ResizeObserver === 'function' ? new win.ResizeObserver(schedule) : null;
    const mutationObserver = new win.MutationObserver(schedule);
    zone.runOutsideAngular(() => {
      resizeObserver?.observe(viewport);
      resizeObserver?.observe(element);
      mutationObserver.observe(viewport, {
        subtree: true,
        childList: true,
        attributes: true,
        attributeFilter: ['data-docx-hf-active', 'data-docx-note-scope'],
      });
      viewport.addEventListener('scroll', schedule, { passive: true });
      win.addEventListener('resize', schedule);
    });
    update();

    onCleanup(() => {
      if (frame) win.cancelAnimationFrame(frame);
      resizeObserver?.disconnect();
      mutationObserver.disconnect();
      viewport.removeEventListener('scroll', schedule);
      win.removeEventListener('resize', schedule);
    });
  });

  inject(DestroyRef).onDestroy(() => style.set(HIDDEN));
  return computed(() => {
    const { maxWidth, ...rest } = style();
    const css: Record<string, string> = {};
    for (const [key, value] of Object.entries(rest)) if (value !== undefined) css[key] = value;
    if (maxWidth !== undefined) css['max-width'] = maxWidth;
    return css;
  });
}
