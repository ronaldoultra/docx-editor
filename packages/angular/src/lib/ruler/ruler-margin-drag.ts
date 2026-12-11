import { signal, type Signal } from '@angular/core';
import type { PageSetup } from '@docx-editor.dev/core/contracts/editor';
import { injectPageSetup } from '../page-setup/page-setup';

/** A page margin that a ruler moves. @internal */
export type RulerMarginSide = 'top' | 'right' | 'bottom' | 'left';

/** The margins, in twips, that a drag shows but has not applied yet. @internal */
export type PendingMargins = Partial<Record<RulerMarginSide, number>>;

/** What {@link injectRulerMarginDrag} returns. @internal */
export interface RulerMarginDrag {
  /** The page setup of the caret's section, or `null` before a document is open. */
  readonly pageSetup: Signal<PageSetup | null>;
  /** True when the engine can change the page setup now. */
  readonly isEnabled: Signal<boolean>;
  /** The margins that the drag shows. */
  readonly pending: Signal<PendingMargins>;
  /** Show a new margin while the drag moves. Nothing changes in the document yet. */
  preview(side: RulerMarginSide, twips: number): void;
  /** Apply every shown margin to the caret's section as one undo step. */
  commit(): void;
}

/**
 * A margin drag of a ruler: the drag shows its margins at once, and the release applies them
 * to the section at the caret as one undo step. Call it in an injection context.
 *
 * @internal
 */
export function injectRulerMarginDrag(): RulerMarginDrag {
  const { pageSetup, isEnabled, apply } = injectPageSetup();
  const pending = signal<PendingMargins>({});
  return {
    pageSetup,
    isEnabled,
    pending: pending.asReadonly(),
    preview: (side, twips) =>
      pending.update((current) => ({ ...current, [side]: Math.round(twips) })),
    commit: () => {
      const current = pending();
      pending.set({});
      if (Object.keys(current).length === 0) return;
      apply({
        ...(current.top !== undefined ? { marginTopTwips: current.top } : {}),
        ...(current.right !== undefined ? { marginRightTwips: current.right } : {}),
        ...(current.bottom !== undefined ? { marginBottomTwips: current.bottom } : {}),
        ...(current.left !== undefined ? { marginLeftTwips: current.left } : {}),
        scope: 'section',
      });
    },
  };
}

/** The page setup with the shown margins of a drag. @internal */
export function previewedPageSetup(
  pageSetup: PageSetup | null,
  pending: PendingMargins
): PageSetup | null {
  if (!pageSetup || Object.keys(pending).length === 0) return pageSetup;
  return { ...pageSetup, marginsTwips: { ...pageSetup.marginsTwips, ...pending } };
}
