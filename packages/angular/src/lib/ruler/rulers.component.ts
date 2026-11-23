import {
  ChangeDetectionStrategy,
  Component,
  ViewEncapsulation,
  computed,
  effect,
  input,
  signal,
  untracked,
  type InputSignal,
  type Signal,
} from '@angular/core';
import type { EditorSnapshot, PageSetup } from '@docx-editor.dev/core/contracts/editor';
import { hostWindowOf } from '@docx-editor.dev/core/editor';
import { injectEditorState } from '../editor-state';
import { injectChromeDir } from '../i18n';
import { injectNavigationLayout } from '../navigation/navigation-layout';
import { selectDocumentAbsent } from '../navigation/navigation-parts.component';
import {
  injectRulerMarginDrag,
  previewedPageSetup,
  type RulerMarginDrag,
} from './ruler-margin-drag';
import { twipsToPixels } from './ruler-units';
import { DocxVerticalRulerComponent } from './vertical-ruler.component';

const selectZoom = (snapshot: EditorSnapshot): number => snapshot.zoom;
const selectOpening = (snapshot: EditorSnapshot): boolean => snapshot.isOpening === true;

/**
 * The space, in px, that a review rail keeps at each side of the page.
 * TODO(phase 10): read the review gutter of the root, as the Vue rulers do.
 */
const NO_REVIEW_GUTTER = { inlineStart: 0, inlineEnd: 0 } as const;

/** The `clientWidth` of the root's scroll container, or `null` without a viewport. */
function injectViewportClientWidth(): Signal<number | null> {
  const layout = injectNavigationLayout();
  const width = signal<number | null>(null);
  effect((onCleanup) => {
    const element = layout?.viewport() ?? null;
    if (!element) {
      width.set(null);
      return;
    }
    const measure = () => width.set(element.clientWidth);
    untracked(measure);
    const view = hostWindowOf(element);
    if (typeof view.ResizeObserver === 'undefined') return;
    const observer = new view.ResizeObserver(measure);
    observer.observe(element);
    onCleanup(() => observer.disconnect());
  });
  return width.asReadonly();
}

/**
 * The frame of the horizontal ruler. It keeps the ruler's row while a document is open, and it
 * moves the ruler clear of an open navigation pane. While a replacement document opens, it
 * carries `docx-ruler-frame--opening`, so the stylesheet changes its reservation without a
 * transition.
 *
 * @internal
 */
@Component({
  selector: 'docx-ruler-frame',
  changeDetection: ChangeDetectionStrategy.OnPush,
  encapsulation: ViewEncapsulation.None,
  host: { style: 'display: contents' },
  template: `
    @if (!absent()) {
      <div
        [class]="frameClass()"
        [attr.data-chrome-dir]="rtl() ? 'rtl' : null"
        [style]="frameStyle()"
      >
        <ng-content />
      </div>
    }
  `,
})
export class DocxRulerFrameComponent {
  private readonly layout = injectNavigationLayout();
  private readonly chromeDir = injectChromeDir();
  /** @internal */
  protected readonly absent: Signal<boolean> = injectEditorState(selectDocumentAbsent);
  private readonly opening = injectEditorState(selectOpening);

  /** True when the review column, and with it the navigation pane, is at the left. @internal */
  // TODO(phase 10): follow the `dir` of the host page too, as the Vue review column side does.
  protected readonly rtl: Signal<boolean> = computed(() => this.chromeDir() === 'rtl');

  /** @internal */
  protected readonly frameClass: Signal<string> = computed(
    () => `docx-ruler-frame${this.opening() ? ' docx-ruler-frame--opening' : ''}`
  );

  /** Physical paddings, as the scroll container has them. @internal */
  protected readonly frameStyle: Signal<Readonly<Record<string, string>>> = computed(() => {
    const shift = this.layout?.shift() ?? 0;
    const rtl = this.rtl();
    const left = rtl ? NO_REVIEW_GUTTER.inlineEnd : NO_REVIEW_GUTTER.inlineStart;
    const right = rtl ? NO_REVIEW_GUTTER.inlineStart : NO_REVIEW_GUTTER.inlineEnd;
    return {
      'padding-left': `${(rtl ? 0 : shift) + left}px`,
      'padding-right': `${(rtl ? shift : 0) + right}px`,
    };
  });
}

/**
 * The vertical ruler of the enclosing editor root. It shows the page height and the margins of
 * the section at the caret. Its margin markers apply a new top or bottom margin to that section
 * as one undo step. It hides when no document is open, and when the page is wider than the
 * room beside it.
 *
 * @example
 * ```html
 * <div style="display: flex">
 *   <docx-editor-vertical-ruler unit="cm" />
 *   <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
 * </div>
 * ```
 *
 * @public
 */
@Component({
  selector: 'docx-editor-vertical-ruler',
  imports: [DocxVerticalRulerComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  encapsulation: ViewEncapsulation.None,
  host: { style: 'display: contents' },
  template: `
    @if (shown()) {
      <docx-vertical-ruler
        [pageSetup]="previewed()"
        [zoom]="zoom()"
        [editable]="drag.isEnabled()"
        [unit]="unit() ?? 'inch'"
        [className]="className()"
        [styles]="styles()"
        (topMarginChange)="drag.preview('top', $event)"
        (bottomMarginChange)="drag.preview('bottom', $event)"
        (marginDragEnd)="drag.commit()"
      />
    }
  `,
})
export class DocxEditorVerticalRulerComponent {
  /** The unit of the ticks and the key step. Defaults to `'inch'`. */
  readonly unit: InputSignal<'inch' | 'cm' | undefined> = input<'inch' | 'cm' | undefined>(
    undefined
  );
  /** Extra classes for the ruler. */
  readonly className: InputSignal<string | undefined> = input<string | undefined>(undefined);
  /** Inline styles for the ruler. */
  readonly styles: InputSignal<Readonly<Record<string, string>> | undefined> = input<
    Readonly<Record<string, string>> | undefined
  >(undefined);

  /** @internal */
  protected readonly drag: RulerMarginDrag = injectRulerMarginDrag();
  /** @internal */
  protected readonly zoom: Signal<number> = injectEditorState(selectZoom);
  private readonly absent = injectEditorState(selectDocumentAbsent);
  private readonly layout = injectNavigationLayout();
  private readonly viewportWidth = injectViewportClientWidth();

  /** @internal */
  protected readonly previewed: Signal<PageSetup | null> = computed(() =>
    previewedPageSetup(this.drag.pageSetup(), this.drag.pending())
  );

  /** @internal */
  protected readonly shown: Signal<boolean> = computed(() => {
    if (this.absent()) return false;
    const width = this.viewportWidth();
    const pageSetup = this.drag.pageSetup();
    if (width === null || width <= 0 || !pageSetup) return true;
    const pageWidth = twipsToPixels(pageSetup.pageWidthTwips) * this.zoom();
    const shift = this.layout?.shift() ?? 0;
    return pageWidth <= width - shift - NO_REVIEW_GUTTER.inlineStart - NO_REVIEW_GUTTER.inlineEnd;
  });
}
