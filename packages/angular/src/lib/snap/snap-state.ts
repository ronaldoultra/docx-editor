// The root-level snap state: the `snap` options of the root, and the guides that the guide
// overlay draws. A move drag and a text block drop write the guides; the overlay reads them.
import { Injectable, computed, inject, signal, type Signal } from '@angular/core';
import type { DrawingSnapBox, DrawingSnapGuide, DrawingSnapResult } from '@docx-editor.dev/core';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import {
  DEFAULT_SNAP_OPTIONS,
  snapOptionsInPoints,
  type DocxEditorResolvedSnapOptions,
} from './snap-options';

/** The guides of one page, and the planned box of a drop, if any. @internal */
export interface SnapGuidesView {
  readonly pageIndex: number;
  readonly guides: readonly DrawingSnapGuide[];
  /** The box that a drop will insert, in points from the top-left corner of the page box. */
  readonly ghost?: DrawingSnapBox;
}

/** One snap request, in points from the top-left corner of the page box. @internal */
export interface SnapBoxRequest {
  readonly pageIndex: number;
  readonly box: DrawingSnapBox;
  /** The moving drawing, which gives no targets. */
  readonly excludeDrawingNodeId?: string;
  /** Do not snap, as while Alt is held. */
  readonly bypass?: boolean;
}

function sameGuide(a: DrawingSnapGuide, b: DrawingSnapGuide): boolean {
  return (
    a.axis === b.axis &&
    a.kind === b.kind &&
    a.positionPt === b.positionPt &&
    a.fromPt === b.fromPt &&
    a.toPt === b.toPt
  );
}

function sameBox(a: DrawingSnapBox | undefined, b: DrawingSnapBox | undefined): boolean {
  if (a === b) return true;
  if (!a || !b) return false;
  return (
    a.leftPt === b.leftPt &&
    a.topPt === b.topPt &&
    a.widthPt === b.widthPt &&
    a.heightPt === b.heightPt
  );
}

function sameView(a: SnapGuidesView | null, b: SnapGuidesView | null): boolean {
  if (a === b) return true;
  if (!a || !b || a.pageIndex !== b.pageIndex || a.guides.length !== b.guides.length) return false;
  if (!sameBox(a.ghost, b.ghost)) return false;
  return a.guides.every((guide, index) => sameGuide(guide, b.guides[index]!));
}

/**
 * The snap options and the visible guides of one root. The root gives it the `snap` input. A
 * pane with its own `snap` input passes its options to {@link DocxSnapState.snap}.
 *
 * @internal
 */
@Injectable()
export class DocxSnapState {
  private readonly source = signal<() => DocxEditorResolvedSnapOptions | null>(
    () => DEFAULT_SNAP_OPTIONS
  );
  private readonly view = signal<SnapGuidesView | null>(null, { equal: sameView });

  /** The `snap` options of the root, or `null` while snapping is off. */
  readonly options: Signal<DocxEditorResolvedSnapOptions | null> = computed(() => this.source()());

  /** The guides to draw, or `null`. */
  readonly guides: Signal<SnapGuidesView | null> = this.view.asReadonly();

  /** Read the root options from `read`. */
  use(read: () => DocxEditorResolvedSnapOptions | null): void {
    this.source.set(read);
  }

  /**
   * Snap `request.box` through the engine `snapDrawingBox` query. With snapping off, with
   * `bypass`, or with no surface, the box does not move and the result has no guides.
   */
  snap(
    editor: DocxEditorInstance,
    request: SnapBoxRequest,
    options: DocxEditorResolvedSnapOptions | null = this.options()
  ): DrawingSnapResult {
    const surface = editor.surface;
    if (!options || request.bypass || !surface) return { box: request.box, guides: [] };
    const engineOptions = snapOptionsInPoints(options, surface.overlayCoordinates().paintScale);
    return editor.query({
      type: 'snapDrawingBox',
      pageIndex: request.pageIndex,
      box: request.box,
      ...(request.excludeDrawingNodeId !== undefined
        ? { excludeDrawingNodeId: request.excludeDrawingNodeId }
        : {}),
      options: engineOptions,
    });
  }

  /**
   * Show `guides` on page `pageIndex`, with the planned box `ghost` of a drop. An empty list
   * with no ghost clears the view.
   */
  show(pageIndex: number, guides: readonly DrawingSnapGuide[], ghost?: DrawingSnapBox): void {
    if (guides.length === 0 && !ghost) {
      this.view.set(null);
      return;
    }
    this.view.set(ghost ? { pageIndex, guides, ghost } : { pageIndex, guides });
  }

  /** Remove the guides. */
  clear(): void {
    this.view.set(null);
  }
}

/** The snap state of the nearest root, or `null` outside a root. @internal */
export function injectSnapState(): DocxSnapState | null {
  return inject(DocxSnapState, { optional: true });
}
