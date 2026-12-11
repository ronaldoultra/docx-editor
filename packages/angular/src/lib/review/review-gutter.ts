// How much room the review rail takes at each inline edge of the scroll container.
//
// The column is either fully reserved or not at all. When the viewport cannot afford it,
// `overflow: 'float'` mirrors the marker strip onto both edges so the page centres, and
// `overflow: 'scroll'` keeps the full column and the page's start clearance: the page keeps
// one size whether the pane is open or closed, and the viewport scrolls sideways. A closed
// pane reserves the mirrored strip either way.

import { REVIEW_MARKERS_GUTTER_PX } from '@docx-editor.dev/core/editor';

/** Full reservation for the card column and page-edge gap. @public */
export const REVIEW_PANE_GUTTER = 316;

/** Reservation for markers and the add-comment button. @public */
export const REVIEW_MARKERS_GUTTER = REVIEW_MARKERS_GUTTER_PX;

/** Page-edge clearance required before the full column stands. @public */
export const REVIEW_GUTTER_PAGE_CLEARANCE = 24;

/** Scroll-container reservations on each inline edge. @public */
export interface ReviewGutter {
  readonly inlineStart: number;
  readonly inlineEnd: number;
}

const FULL_COLUMN: ReviewGutter = { inlineStart: 0, inlineEnd: REVIEW_PANE_GUTTER };
const BALANCED_STRIP: ReviewGutter = {
  inlineStart: REVIEW_MARKERS_GUTTER,
  inlineEnd: REVIEW_MARKERS_GUTTER,
};

/** The gutter when no review rail claims the viewport. @internal */
export const NO_REVIEW_GUTTER: ReviewGutter = { inlineStart: 0, inlineEnd: 0 };

/**
 * `overflow: 'scroll'` when the column does not fit: the full column at the end, and the
 * page's clearance at the start, so the sheet does not sit flush against the viewport edge
 * while the viewport scrolls sideways to the cards.
 */
const SCROLLING_COLUMN: ReviewGutter = {
  inlineStart: REVIEW_GUTTER_PAGE_CLEARANCE,
  inlineEnd: REVIEW_PANE_GUTTER,
};

/**
 * Whether the gutter is the `overflow: 'scroll'` column that did not fit: the full column
 * stands at the end, but the viewport scrolls sideways to reach it, so only the marker strip
 * is on screen beside the page.
 *
 * @internal
 */
export function reviewGutterScrolls(gutter: ReviewGutter): boolean {
  return (
    gutter.inlineStart === SCROLLING_COLUMN.inlineStart &&
    gutter.inlineEnd === SCROLLING_COLUMN.inlineEnd
  );
}

/**
 * The part of the measured inline-end padding that is on screen. Under a scrolling column
 * the cards sit past the visible edge, so only the marker strip takes room beside the page.
 *
 * @internal
 */
export function visibleInlineEndReservation(gutter: ReviewGutter, measured: number): number {
  if (!reviewGutterScrolls(gutter)) return measured;
  return Math.max(0, measured - (REVIEW_PANE_GUTTER - REVIEW_MARKERS_GUTTER));
}

/**
 * The side of the page the review column takes. A right-to-left interface reads the page
 * from the right, so its comments sit on the left. The scroll container keeps a
 * left-to-right base for its scroll offsets, so the side is physical.
 *
 * @internal
 */
export type ReviewColumnSide = 'left' | 'right';

/** The physical paddings for `gutter` with the column on `side`. @internal */
export function physicalReviewGutter(
  gutter: ReviewGutter,
  side: ReviewColumnSide
): { readonly left: number; readonly right: number } {
  return side === 'left'
    ? { left: gutter.inlineEnd, right: gutter.inlineStart }
    : { left: gutter.inlineStart, right: gutter.inlineEnd };
}

/** Inputs for {@link reviewGutter}. @public */
export interface ReviewGutterInput {
  readonly open: boolean;
  readonly viewportWidth: number;
  readonly pageWidthPx: number;
  readonly inlineStartReservation?: number;
  readonly docked?: boolean;
  /** `overflow: 'scroll'`: the full column stands even when it does not fit. */
  readonly scroll?: boolean;
}

/** Returns the inline-edge reservations for the current rail geometry. @public */
export function reviewGutter({
  open,
  viewportWidth,
  pageWidthPx,
  inlineStartReservation = 0,
  docked = false,
  scroll = false,
}: ReviewGutterInput): ReviewGutter {
  if (!open) return BALANCED_STRIP;
  if (docked) return FULL_COLUMN;
  if (!Number.isFinite(viewportWidth) || viewportWidth <= 0) return FULL_COLUMN;
  if (!Number.isFinite(pageWidthPx) || pageWidthPx <= 0) return FULL_COLUMN;
  const start =
    Number.isFinite(inlineStartReservation) && inlineStartReservation > 0
      ? inlineStartReservation
      : 0;
  const leftover = viewportWidth - start - pageWidthPx - 2 * REVIEW_GUTTER_PAGE_CLEARANCE;
  if (leftover >= REVIEW_PANE_GUTTER) return FULL_COLUMN;
  return scroll ? SCROLLING_COLUMN : BALANCED_STRIP;
}
