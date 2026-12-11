// The snapped plan of a drop that inserts a floating text box: the box that `insertTextBox` with
// `at` makes under the pointer, snapped through the root snap state, and the margin-relative
// position that puts the new box at the snapped place. The text blocks pane uses it in
// `'textbox'` mode, and the report designer Fields pane uses it in its `'textbox'` drop mode.
import type { DrawingSnapBox, DrawingSnapGuide } from '@docx-editor.dev/core';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import type { DocxEditorResolvedSnapOptions } from './snap-options';
import type { DocxSnapState } from './snap-state';

/** A box position, in points from the top-left corner of the margin box. @internal */
export interface BoxDropPosition {
  /** The left edge, in points from the left edge of the margin box. */
  readonly leftPt: number;
  /** The top edge, in points from the top edge of the margin box. */
  readonly topPt: number;
}

/** The planned box of a drop, snapped. @internal */
export interface BoxDropPlan {
  readonly pageIndex: number;
  /** The snapped box, in points from the top-left corner of the page box. */
  readonly box: DrawingSnapBox;
  readonly guides: readonly DrawingSnapGuide[];
  /** The position for `insertTextBox`, relative to the margin box of the page. */
  readonly position: BoxDropPosition;
}

/**
 * Plan a text box drop at client pixels `(clientX, clientY)`. `fitText` plans the box that fits
 * its text (`fit: 'text'`). Returns `null` where the insert refuses. With no snap state, snapping
 * off (`options` is `null`), or `bypass`, the box is the planned box with no guides.
 *
 * @internal
 */
export function planBoxDrop(
  editor: DocxEditorInstance,
  state: DocxSnapState | null,
  options: DocxEditorResolvedSnapOptions | null,
  fitText: boolean,
  clientX: number,
  clientY: number,
  bypass: boolean
): BoxDropPlan | null {
  const placement = editor.query({
    type: 'textBoxPlacement',
    clientX,
    clientY,
    ...(fitText ? { fit: 'text' as const } : {}),
  });
  if (!placement) return null;
  const planned: DrawingSnapBox = {
    leftPt: placement.leftPt,
    topPt: placement.topPt,
    widthPt: placement.widthPt,
    heightPt: placement.heightPt,
  };
  const snapped = state
    ? state.snap(editor, { pageIndex: placement.pageIndex, box: planned, bypass }, options)
    : { box: planned, guides: [] };
  return {
    pageIndex: placement.pageIndex,
    box: snapped.box,
    guides: snapped.guides,
    position: {
      leftPt: snapped.box.leftPt - placement.marginLeftPt,
      topPt: snapped.box.topPt - placement.marginTopPt,
    },
  };
}
