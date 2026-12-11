import { computed, effect, signal, untracked, type Signal } from '@angular/core';
import type { EditorSnapshot, PageSetup } from '@docx-editor.dev/core/contracts/editor';
import {
  hostDirectionOf,
  hostWindowOf,
  observeHostDirection,
  reviewPaneEntitledZoom,
} from '@docx-editor.dev/core/editor';
import { injectEditorState } from '../editor-state';
import { injectChromeDir } from '../i18n';
import { injectNavigationLayout } from '../navigation/navigation-layout';
import { twipsToPixels } from '../ruler/ruler-units';
import {
  NO_REVIEW_GUTTER,
  reviewGutter,
  type ReviewColumnSide,
  type ReviewGutter,
} from './review-gutter';
import { claimsReviewGutter, injectReviewRailRegistry } from './review-rail';

interface GutterGeometry {
  readonly pageSetup: PageSetup | null;
  readonly reviewPaneOpen: boolean;
  readonly entitledZoom: number | null;
  readonly scroll: boolean;
}

const selectGutterGeometry = (snapshot: EditorSnapshot): GutterGeometry => ({
  pageSetup: snapshot.pageSetup ?? null,
  reviewPaneOpen: snapshot.reviewPaneOpen ?? true,
  entitledZoom: reviewPaneEntitledZoom(
    snapshot.zoomMode,
    snapshot.zoom,
    snapshot.reviewPane.overflow
  ),
  scroll: snapshot.reviewPane.overflow === 'scroll',
});

const sameGutterGeometry = (a: GutterGeometry, b: GutterGeometry): boolean =>
  a.reviewPaneOpen === b.reviewPaneOpen &&
  a.scroll === b.scroll &&
  a.entitledZoom === b.entitledZoom &&
  a.pageSetup?.pageWidthTwips === b.pageSetup?.pageWidthTwips;

const sameGutter = (a: ReviewGutter, b: ReviewGutter): boolean =>
  a.inlineStart === b.inlineStart && a.inlineEnd === b.inlineEnd;

/**
 * The live review rail reservation of the enclosing root: the padding that the viewport keeps
 * at each inline edge for the review column. It is `{ inlineStart: 0, inlineEnd: 0 }` while
 * no column claims the gutter (see `ReviewRailContext`). It follows the review pane state, the
 * zoom, the page width, the navigation pane, and the width of the viewport. Call it in an
 * injection context.
 *
 * @public
 */
export function injectReviewGutter(): Signal<ReviewGutter> {
  const rail = injectReviewRailRegistry();
  const geometry = injectEditorState(selectGutterGeometry, sameGutterGeometry);
  const layout = injectNavigationLayout();
  const viewportWidth = signal(0);
  const lastPageWidthTwips = signal<number | null>(null);

  effect((onCleanup) => {
    const element = layout?.viewport() ?? null;
    if (!element) {
      viewportWidth.set(0);
      return;
    }
    const measure = () => viewportWidth.set(element.clientWidth);
    untracked(measure);
    const view = hostWindowOf(element);
    if (typeof view.ResizeObserver === 'undefined') return;
    const observer = new view.ResizeObserver(measure);
    observer.observe(element);
    onCleanup(() => observer.disconnect());
  });
  effect(() => {
    const pageSetup = geometry().pageSetup;
    if (pageSetup) untracked(() => lastPageWidthTwips.set(pageSetup.pageWidthTwips));
  });

  return computed(
    () => {
      if (!claimsReviewGutter(rail())) return NO_REVIEW_GUTTER;
      const current = geometry();
      const pageWidthTwips = current.pageSetup?.pageWidthTwips ?? lastPageWidthTwips();
      return reviewGutter({
        open: current.reviewPaneOpen,
        viewportWidth: viewportWidth(),
        pageWidthPx:
          pageWidthTwips === null || current.entitledZoom === null
            ? 0
            : twipsToPixels(pageWidthTwips) * current.entitledZoom,
        inlineStartReservation: layout?.reservation() ?? 0,
        docked: current.entitledZoom === null,
        scroll: current.scroll,
      });
    },
    { equal: sameGutter }
  );
}

/**
 * The side of the page that the review column takes: the left when the interface reads right
 * to left. The direction of the `DocxEditorI18n` provider comes first. Without one, the `dir`
 * attribute nearest the viewport decides, as it does for the toolbar.
 *
 * @internal
 */
export function injectReviewColumnSide(): Signal<ReviewColumnSide> {
  const chrome = injectChromeDir();
  const layout = injectNavigationLayout();
  const host = signal<'ltr' | 'rtl'>('ltr');
  effect((onCleanup) => {
    const around = layout?.viewport()?.parentElement ?? null;
    // A provider's decision wins, so the host needs no watching then.
    if (chrome() || !around) return;
    // `dir` attributes, not the computed style: a computed style needs a layout pass.
    const read = () => host.set(hostDirectionOf(around));
    untracked(read);
    onCleanup(observeHostDirection(around, read));
  });
  return computed(() => ((chrome() ?? host()) === 'rtl' ? 'left' : 'right'));
}
