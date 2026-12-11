// The review card placement.

import { describe, expect, test } from 'vitest';
import {
  REVIEW_CARD_ESTIMATED_HEIGHT,
  layoutReviewCards,
  type ReviewCardAnchor,
} from './review-card-layout';

const GAP = 8;

function tops(items: readonly ReviewCardAnchor[], heights: Record<string, number>): number[] {
  return layoutReviewCards(items, new Map(Object.entries(heights)), GAP).map((card) => card.top);
}

describe('layoutReviewCards', () => {
  test('a card sits at its anchor when nothing is above it', () => {
    expect(tops([{ key: 'a', anchorY: 120 }], { a: 50 })).toEqual([120]);
  });

  test('two anchors on one line stack, the second below the first, with no overlap', () => {
    const cards = layoutReviewCards(
      [
        { key: 'a', anchorY: 200 },
        { key: 'b', anchorY: 200 },
      ],
      new Map([
        ['a', 60],
        ['b', 40],
      ]),
      GAP
    );
    expect(cards.map((card) => card.top)).toEqual([200, 268]);
    expect(cards[1]!.top).toBeGreaterThanOrEqual(cards[0]!.top + cards[0]!.height);
  });

  test('a card whose anchor is far below keeps its anchor', () => {
    expect(
      tops(
        [
          { key: 'a', anchorY: 0 },
          { key: 'b', anchorY: 900 },
        ],
        { a: 60, b: 40 }
      )
    ).toEqual([0, 900]);
  });

  test('a null anchor follows the previous card', () => {
    expect(
      tops(
        [
          { key: 'a', anchorY: 100 },
          { key: 'b', anchorY: null },
          { key: 'c', anchorY: 120 },
        ],
        { a: 50, b: 30, c: 20 }
      )
    ).toEqual([100, 158, 196]);
  });

  test('a null anchor first starts at the top', () => {
    expect(tops([{ key: 'a', anchorY: null }], { a: 30 })).toEqual([0]);
  });

  test('cards keep document order when a later anchor sits higher', () => {
    const cards = layoutReviewCards(
      [
        { key: 'a', anchorY: 500 },
        { key: 'b', anchorY: 100 },
      ],
      new Map([
        ['a', 40],
        ['b', 40],
      ]),
      GAP
    );
    expect(cards.map((card) => card.key)).toEqual(['a', 'b']);
    expect(cards.map((card) => card.top)).toEqual([500, 548]);
  });

  test('an unmeasured card takes the estimated height', () => {
    const cards = layoutReviewCards(
      [
        { key: 'a', anchorY: 0 },
        { key: 'b', anchorY: 0 },
      ],
      new Map(),
      GAP
    );
    expect(cards[0]!.height).toBe(REVIEW_CARD_ESTIMATED_HEIGHT);
    expect(cards[1]!.top).toBe(REVIEW_CARD_ESTIMATED_HEIGHT + GAP);
  });

  test('a gap that is not a positive number counts as zero', () => {
    const items = [
      { key: 'a', anchorY: 0 },
      { key: 'b', anchorY: 0 },
    ];
    const heights = new Map([['a', 10]]);
    expect(layoutReviewCards(items, heights, Number.NaN)[1]!.top).toBe(10);
    expect(layoutReviewCards(items, heights, -4)[1]!.top).toBe(10);
  });

  test('the cost is linear: one height read for each item', () => {
    const count = 10_000;
    const items = Array.from({ length: count }, (_, index) => ({
      key: `k${index}`,
      anchorY: index % 3 === 0 ? null : index * 5,
    }));
    let reads = 0;
    const heights = new Map<string, number>();
    const counting: ReadonlyMap<string, number> = Object.assign(Object.create(heights), {
      get: (key: string) => {
        reads += 1;
        return heights.get(key) ?? 20;
      },
    });
    const cards = layoutReviewCards(items, counting, GAP);
    expect(reads).toBe(count);
    expect(cards).toHaveLength(count);
    for (let index = 1; index < count; index += 1) {
      expect(cards[index]!.top).toBeGreaterThanOrEqual(cards[index - 1]!.top + 20 + GAP);
    }
  });
});
