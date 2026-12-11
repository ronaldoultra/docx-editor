import {
  ChangeDetectionStrategy,
  Component,
  DestroyRef,
  ElementRef,
  NgZone,
  ViewEncapsulation,
  computed,
  inject,
  type Signal,
} from '@angular/core';
import { isElementNode } from '@docx-editor.dev/core/editor';
import { injectOwnScopeClassName } from './color-mode';
import { DOCX_EDITOR_SCOPED, injectDocxEditor } from './context';
import { injectEditorState } from './editor-state';
import { injectTranslation } from './i18n';
import { injectNavigationLayout } from './navigation/navigation-layout';
import { REVIEW_MARKERS_GUTTER, type ReviewGutter } from './review/review-gutter';
import { injectReviewColumnSide, injectReviewGutter } from './review/review-gutter-live';
import { claimsReviewGutter, injectReviewRailRegistry } from './review/review-rail';
import { zoomLevelForShortcut } from './zoom-levels';

/**
 * The scroll container of the pages. Put `<docx-editor-content>` inside it.
 *
 * The element carries the `docx-editor__scroll-container` class that the engine stylesheet and
 * geometry expect, and it is a named `region`. With Ctrl or Cmd, the `+`, `-`, and `0` keys
 * zoom the pages.
 *
 * @public
 */
@Component({
  selector: 'docx-editor-viewport',
  changeDetection: ChangeDetectionStrategy.OnPush,
  encapsulation: ViewEncapsulation.None,
  providers: [{ provide: DOCX_EDITOR_SCOPED, useValue: true }],
  host: {
    class:
      'docx-editor-one-surface docx-editor-one-surface__viewport docx-editor__scroll-container',
    '[class.docx-editor]': 'scoped()',
    '[class.dark]': 'dark()',
    'data-testid': 'docx-editor-scroll',
    tabindex: '0',
    role: 'region',
    '[attr.aria-label]': 'label()',
    '[attr.data-zoom-fit]': "fitting() ? '' : null",
    '[style.--docx-nav-shift]': 'navShift()',
    '[style.--docx-review-gutter]': "reserve() ? gutter().inlineEnd + 'px' : null",
    '[style.--docx-review-gutter-start]': "reserve() ? gutter().inlineStart + 'px' : null",
    '[style.--docx-review-strip]': 'reserve() ? reviewStrip : null',
    '[attr.data-review-pane]': "reserve() ? (paneOpen() ? 'open' : 'closed') : null",
    '[attr.data-chrome-dir]': "columnSide() === 'left' ? 'rtl' : null",
    '[attr.data-review-side]': "reserve() && columnSide() === 'left' ? 'left' : null",
  },
  template: '<ng-content />',
})
export class DocxEditorViewportComponent {
  private readonly editor = injectDocxEditor();
  private readonly scope = injectOwnScopeClassName();
  private readonly translation = injectTranslation();

  /** @internal */
  protected readonly scoped = computed(() => this.scope() !== '');
  /** @internal */
  protected readonly dark = computed(() => this.scope().includes('dark'));
  /** @internal */
  protected readonly label = computed(() => this.translation.t()('editor.documentViewport'));
  /** @internal */
  protected readonly fitting = injectEditorState((snapshot) => snapshot.zoomMode?.type === 'fit');
  private readonly layout = injectNavigationLayout();
  /** The padding that keeps the page clear of an open navigation pane. @internal */
  protected readonly navShift = computed(() => `${this.layout?.shift() ?? 0}px`);
  private readonly rail = injectReviewRailRegistry();
  /** True while a review column claims the gutter. @internal */
  protected readonly reserve: Signal<boolean> = computed(() => claimsReviewGutter(this.rail()));
  /** The review rail reservation at each inline edge. @internal */
  protected readonly gutter: Signal<ReviewGutter> = injectReviewGutter();
  /** @internal */
  protected readonly paneOpen: Signal<boolean> = injectEditorState(
    (snapshot) => snapshot.reviewPaneOpen ?? true
  );
  /**
   * The side of the review column. A right-to-left interface puts it, and the navigation pane
   * shift, at the left. The custom properties stay logical: the stylesheet maps them under
   * `data-chrome-dir`, which also turns this scroller right to left.
   *
   * @internal
   */
  protected readonly columnSide: Signal<'left' | 'right'> = injectReviewColumnSide();
  /**
   * What a closed pane reserves on both edges. Under `overflow: 'scroll'` the fit subtracts
   * it in both pane states, so the page keeps one size.
   *
   * @internal
   */
  protected readonly reviewStrip: string = `${2 * REVIEW_MARKERS_GUTTER}px`;

  constructor() {
    const element: HTMLElement = inject(ElementRef).nativeElement;
    // The navigation pane measures this element and pads it through the shift.
    this.layout?.setViewport(element);
    const onKeyDown = (event: KeyboardEvent) => {
      const editor = this.editor();
      if (!editor || !(event.metaKey || event.ctrlKey) || event.altKey) return;
      const target = event.target;
      if (isElementNode(target) && target.closest('input, textarea, select, [role="dialog"]')) {
        return;
      }
      const next = zoomLevelForShortcut(event.key, editor.getZoom());
      if (next === null) return;
      event.preventDefault();
      editor.setZoom(next);
    };
    // A capture listener, so the shortcut wins over the page's own key handling.
    inject(NgZone).runOutsideAngular(() => element.addEventListener('keydown', onKeyDown, true));
    inject(DestroyRef).onDestroy(() => {
      element.removeEventListener('keydown', onKeyDown, true);
      if (this.layout?.viewport() === element) this.layout.setViewport(null);
    });
  }
}
