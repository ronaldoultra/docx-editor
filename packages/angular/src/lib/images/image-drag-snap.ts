// The snap step of a move drag of an anchored drawing. The overlay gives the raw pointer delta;
// this step snaps the moved box through the root snap state and gives the delta to preview and
// to commit, with the guides to show.
import type { DrawingSnapGuide } from '@docx-editor.dev/core';
import type { DocxEditorInstance, ImageInteractionSession } from '@docx-editor.dev/core/editor';
import type { DocxSnapState } from '../snap/snap-state';

/** A move delta in points, on the page-content frame of the drawing. @internal */
export interface ImageDragDelta {
  readonly deltaXPt: number;
  readonly deltaYPt: number;
}

/** A snapped move delta and the guides that explain it. @internal */
export interface ImageDragSnap extends ImageDragDelta {
  readonly pageIndex: number;
  readonly guides: readonly DrawingSnapGuide[];
}

/**
 * Whether a move changes the offset of the drawing on each axis. A `simple` position has both
 * offsets. A `frame` position has an offset only where the file gives one: an axis with an
 * alignment keeps the alignment, so it does not snap.
 */
function movableAxes(session: ImageInteractionSession): {
  readonly x: boolean;
  readonly y: boolean;
} {
  const position = session.startPosition;
  if (!position) return { x: false, y: false };
  if (position.mode === 'simple') return { x: true, y: true };
  return { x: position.horizontalEmu !== undefined, y: position.verticalEmu !== undefined };
}

/**
 * Snap the box of a move drag. `delta` is the raw move, with the scroll of the drag in
 * `deltaYPt`. The result keeps the raw delta on an axis that cannot snap and drops the guides
 * of that axis. With no snap state, a resize, an inline drawing, or `bypass`, the result is
 * the raw delta with no guides.
 *
 * @internal
 */
export function snapImageDrag(
  editor: DocxEditorInstance,
  state: DocxSnapState | null,
  session: ImageInteractionSession,
  pageIndex: number,
  delta: ImageDragDelta,
  bypass: boolean
): ImageDragSnap {
  const raw: ImageDragSnap = { ...delta, pageIndex, guides: [] };
  const page = editor.surface?.layout().pages[pageIndex];
  if (!state || bypass || !page || session.mode !== 'move' || session.kind !== 'anchored') {
    return raw;
  }
  const axes = movableAxes(session);
  if (!axes.x && !axes.y) return raw;
  // The session is in the page-content frame; the snap query is relative to the page box.
  const frameLeft = page.contentBox.x - page.box.x;
  const frameTop = page.contentBox.y - page.box.y;
  const start = session.startBounds;
  const box = {
    leftPt: frameLeft + start.x + delta.deltaXPt,
    topPt: frameTop + start.y + delta.deltaYPt,
    widthPt: start.width,
    heightPt: start.height,
  };
  const result = state.snap(editor, {
    pageIndex,
    box,
    excludeDrawingNodeId: session.drawingNodeId,
  });
  return {
    pageIndex,
    deltaXPt: axes.x ? delta.deltaXPt + (result.box.leftPt - box.leftPt) : delta.deltaXPt,
    deltaYPt: axes.y ? delta.deltaYPt + (result.box.topPt - box.topPt) : delta.deltaYPt,
    guides: result.guides.filter((guide) => (guide.axis === 'x' ? axes.x : axes.y)),
  };
}
