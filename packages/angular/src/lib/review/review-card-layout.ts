/**
 * Card placement for the review pane. Pure, so a spec can test it without DOM.
 */

/** What the placement reads from a review item. @internal */
export interface ReviewCardAnchor {
  readonly key: string;
  /** Document-space Y of the anchor, or `null` when the item has no painted range. */
  readonly anchorY: number | null;
}

/** The top of one card, in the pane's own coordinates. @internal */
export interface ReviewCardPosition {
  readonly key: string;
  readonly top: number;
  readonly height: number;
}

/**
 * The height that a card takes before its first measurement. A real height replaces it
 * on the next frame, so the value only has to keep the first stack readable.
 *
 * @internal
 */
export const REVIEW_CARD_ESTIMATED_HEIGHT = 72;

/**
 * Place the review cards beside their anchors.
 *
 * Each card starts at its `anchorY` and moves down past the previous card plus `gap`. A
 * card with no anchor follows the previous card. The cards keep the order of `items`,
 * which is document order. One pass over the items, so the cost is linear.
 *
 * @param items - The review items, in document order.
 * @param heights - The measured card heights by key. A missing key uses
 *   {@link REVIEW_CARD_ESTIMATED_HEIGHT}.
 * @param gap - The space between two cards, in pixels.
 * @returns One position for each item, in the order of `items`.
 *
 * @internal
 */
export function layoutReviewCards(
  items: readonly ReviewCardAnchor[],
  heights: ReadonlyMap<string, number>,
  gap: number
): ReviewCardPosition[] {
  const positions: ReviewCardPosition[] = [];
  const space = Number.isFinite(gap) && gap > 0 ? gap : 0;
  let next = 0;
  for (const item of items) {
    const anchor = item.anchorY;
    const top = anchor !== null && Number.isFinite(anchor) ? Math.max(anchor, next) : next;
    const measured = heights.get(item.key);
    const height =
      measured !== undefined && Number.isFinite(measured) && measured >= 0
        ? measured
        : REVIEW_CARD_ESTIMATED_HEIGHT;
    positions.push({ key: item.key, top, height });
    next = top + height + space;
  }
  return positions;
}
