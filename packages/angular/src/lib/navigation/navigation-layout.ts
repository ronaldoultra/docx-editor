import { Injectable, inject, signal, type Signal } from '@angular/core';

/**
 * What the navigation pane and the viewport of one editor root share: the left padding that
 * moves the page clear of an open pane (`shift`), the space the open pane takes
 * (`reservation`), and the scroll container element. The root provides it. The viewport
 * publishes its element and applies the shift as `--docx-nav-shift`. The pane reads the element
 * and writes the two numbers.
 *
 * @internal
 */
@Injectable()
export class DocxNavigationLayout {
  private readonly shiftSignal = signal(0);
  private readonly reservationSignal = signal(0);
  private readonly viewportSignal = signal<HTMLElement | null>(null);

  /** The left padding, in px, that keeps the page clear of the open pane. */
  readonly shift: Signal<number> = this.shiftSignal.asReadonly();
  /** The space, in px, that the open pane takes beside the page. `0` when it overlays. */
  readonly reservation: Signal<number> = this.reservationSignal.asReadonly();
  /** The scroll container of the pages, while a viewport holds one. */
  readonly viewport: Signal<HTMLElement | null> = this.viewportSignal.asReadonly();

  setShift(px: number): void {
    this.shiftSignal.set(Math.max(0, Math.round(px)));
  }

  setReservation(px: number): void {
    this.reservationSignal.set(Math.max(0, Math.round(px)));
  }

  setViewport(element: HTMLElement | null): void {
    this.viewportSignal.set(element);
  }
}

/** The layout of the enclosing root, or `null` outside a root. @internal */
export function injectNavigationLayout(): DocxNavigationLayout | null {
  return inject(DocxNavigationLayout, { optional: true });
}

const NO_SHIFT: Signal<number> = signal(0).asReadonly();

/**
 * The inline-start padding, in px, that keeps the pages clear of an open navigation pane.
 * Returns `0` while the pane is closed, overlays the page, or outside a root. Call it in an
 * injection context.
 *
 * @public
 */
export function injectNavigationShift(): Signal<number> {
  return injectNavigationLayout()?.shift ?? NO_SHIFT;
}
