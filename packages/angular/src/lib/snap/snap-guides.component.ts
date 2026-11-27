import { ChangeDetectionStrategy, Component, computed, input, type Signal } from '@angular/core';
import type { DrawingSnapGuide, DrawingSnapTargetKind } from '@docx-editor.dev/core';
import {
  overlayFrameToSheetCssPixels,
  overlayHostOrigin,
  type DocxEditorInstance,
} from '@docx-editor.dev/core/editor';
import { injectDocxEditor } from '../context';
import { injectSnapState, type SnapGuidesView } from './snap-state';

/** The thickness of a guide line, in CSS pixels. */
const GUIDE_THICKNESS_PX = 1;

/** A box in CSS pixels of the content mount. @internal */
export interface SnapMountRect {
  readonly left: number;
  readonly top: number;
  readonly width: number;
  readonly height: number;
}

/** One guide line, placed in CSS pixels of the content mount. @internal */
export interface SnapGuideLine extends SnapMountRect {
  readonly axis: 'x' | 'y';
  readonly kind: DrawingSnapTargetKind;
}

/** What the layer draws: the guide lines and the planned box of a drop. */
interface SnapLayerView {
  readonly pageIndex: number;
  readonly lines: readonly SnapGuideLine[];
  readonly ghost: SnapMountRect | null;
}

type Origin = { readonly left: number; readonly top: number };

/**
 * Place a page-relative rectangle in points over the painted page, in CSS pixels of the content
 * mount. `null` when the page is not laid out.
 */
function pageRectToMount(
  editor: DocxEditorInstance,
  pageIndex: number,
  rect: { readonly x: number; readonly y: number; readonly width: number; readonly height: number },
  origin: Origin
): SnapMountRect | null {
  const surface = editor.surface;
  if (!surface) return null;
  const layout = surface.publishedLayout();
  const page =
    layout.pages.find((entry) => entry.index === pageIndex) ?? layout.pages[pageIndex] ?? null;
  if (!page) return null;
  // The rectangle is relative to the page box; the overlay frame is relative to the content box.
  const sheet = overlayFrameToSheetCssPixels(
    layout,
    {
      pageIndex,
      x: page.box.x - page.contentBox.x + rect.x,
      y: page.box.y - page.contentBox.y + rect.y,
      width: rect.width,
      height: rect.height,
    },
    surface.overlayCoordinates()
  );
  return {
    left: origin.left + sheet.left,
    top: origin.top + sheet.top,
    width: sheet.width,
    height: sheet.height,
  };
}

/** Place one page-relative guide over the painted page. */
function guideLine(
  editor: DocxEditorInstance,
  pageIndex: number,
  guide: DrawingSnapGuide,
  origin: Origin
): SnapGuideLine | null {
  const vertical = guide.axis === 'x';
  const start = Math.min(guide.fromPt, guide.toPt);
  const length = Math.abs(guide.toPt - guide.fromPt);
  const rect = pageRectToMount(
    editor,
    pageIndex,
    vertical
      ? { x: guide.positionPt, y: start, width: 0, height: length }
      : { x: start, y: guide.positionPt, width: length, height: 0 },
    origin
  );
  if (!rect) return null;
  const half = GUIDE_THICKNESS_PX / 2;
  return {
    axis: guide.axis,
    kind: guide.kind,
    left: rect.left - (vertical ? half : 0),
    top: rect.top - (vertical ? 0 : half),
    width: vertical ? GUIDE_THICKNESS_PX : rect.width,
    height: vertical ? rect.height : GUIDE_THICKNESS_PX,
  };
}

/**
 * The alignment guides of the current snap over one page, and the planned box of a text block
 * drop. The layer is view furniture: it is `contenteditable=false` and `aria-hidden`, takes no
 * pointer events, uses the `--doc-snap-guide` token, and does not print. Angular creates each
 * element; no markup comes from strings.
 *
 * @internal
 */
@Component({
  selector: 'docx-snap-guides',
  changeDetection: ChangeDetectionStrategy.OnPush,
  host: { style: 'display: contents' },
  template: `@if (layer(); as v) {
    <div
      class="docx-snap-guides"
      contenteditable="false"
      aria-hidden="true"
      data-docx-snap-guides
      [attr.data-page-index]="v.pageIndex"
    >
      @if (v.ghost; as ghost) {
        <div
          class="docx-snap-guides__ghost"
          data-docx-snap-ghost
          [style.left.px]="ghost.left"
          [style.top.px]="ghost.top"
          [style.width.px]="ghost.width"
          [style.height.px]="ghost.height"
        ></div>
      }
      @for (line of v.lines; track $index) {
        <div
          class="docx-snap-guides__line"
          [attr.data-axis]="line.axis"
          [attr.data-kind]="line.kind"
          [style.left.px]="line.left"
          [style.top.px]="line.top"
          [style.width.px]="line.width"
          [style.height.px]="line.height"
        ></div>
      }
    </div>
  }`,
})
export class DocxSnapGuidesComponent {
  /** The surface element that the engine paints the pages into. */
  readonly container = input.required<HTMLElement>();

  private readonly editor = injectDocxEditor();
  private readonly state = injectSnapState();

  private readonly view: Signal<SnapGuidesView | null> = computed(
    () => this.state?.guides() ?? null
  );

  /** The layer to draw, or `null` when there is nothing to show. */
  readonly layer: Signal<SnapLayerView | null> = computed(() => {
    const view = this.view();
    const editor = this.editor();
    if (!view || !editor?.surface) return null;
    // The surface can move inside the mount, so its origin is read with each new view.
    const origin = overlayHostOrigin(this.container());
    const lines = view.guides.flatMap((guide) => {
      const line = guideLine(editor, view.pageIndex, guide, origin);
      return line ? [line] : [];
    });
    const box = view.ghost;
    const ghost = box
      ? pageRectToMount(
          editor,
          view.pageIndex,
          { x: box.leftPt, y: box.topPt, width: box.widthPt, height: box.heightPt },
          origin
        )
      : null;
    if (lines.length === 0 && !ghost) return null;
    return { pageIndex: view.pageIndex, lines, ghost };
  });
}
