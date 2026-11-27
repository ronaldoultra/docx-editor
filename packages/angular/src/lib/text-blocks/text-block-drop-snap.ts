// The snapped plan of a text block drop in `'textbox'` mode: the box that `insertTextBox` with
// `at` makes under the pointer, snapped through the root snap state, and the margin-relative
// position that puts the new box at the snapped place.
import type { DrawingSnapBox, DrawingSnapGuide } from '@docx-editor.dev/core';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import type { DocxEditorResolvedSnapOptions } from '../snap/snap-options';
import type { DocxSnapState } from '../snap/snap-state';
import {
  textBlockHasContent,
  type DocxTextBlock,
  type DocxTextBlockBoxPosition,
} from './text-block-insert';

/** The planned box of a drop, snapped. @internal */
export interface TextBlockDropPlan {
  readonly pageIndex: number;
  /** The snapped box, in points from the top-left corner of the page box. */
  readonly box: DrawingSnapBox;
  readonly guides: readonly DrawingSnapGuide[];
  /** The position for `insertTextBox`, relative to the margin box of the page. */
  readonly position: DocxTextBlockBoxPosition;
}

/**
 * Plan a `'textbox'` drop of `block` at client pixels `(clientX, clientY)`. Returns `null` where
 * the insert refuses. With no snap state, snapping off (`options` is `null`), or `bypass`, the
 * box is the planned box with no guides.
 *
 * @internal
 */
export function planTextBlockDrop(
  editor: DocxEditorInstance,
  state: DocxSnapState | null,
  options: DocxEditorResolvedSnapOptions | null,
  block: DocxTextBlock,
  clientX: number,
  clientY: number,
  bypass: boolean
): TextBlockDropPlan | null {
  const placement = editor.query({
    type: 'textBoxPlacement',
    clientX,
    clientY,
    ...(textBlockHasContent(block) ? { fit: 'text' as const } : {}),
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
