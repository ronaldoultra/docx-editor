import type {
  EditorModule,
  ReviewDisplayMode,
  ReviewModuleContribution,
} from '../contracts/modules.ts';
import type { OoxmlPart } from '../store/package/ooxml-tree.ts';
import type { ReviewRevisionItem } from '../store/store/review-items.ts';
import { collectReviewItems, revisionItemsOf } from '../store/store/review-reads.ts';

const DEFAULT_DISPLAY_MODES: readonly ReviewDisplayMode[] = [
  'all-markup',
  'simple-markup',
  'proposed',
  'original',
];

/**
 * Options for {@link createReviewModule}.
 *
 * @public
 */
export interface ReviewModuleOptions {
  /**
   * The display modes the module unlocks. The module keeps only the modes of the default list
   * (`all-markup`, `simple-markup`, `proposed`, and `original`) that this list names. Omit it to
   * unlock all four.
   */
  readonly displayModes?: readonly ReviewDisplayMode[];
}

/**
 * Creates a review module for `createDocxEditor({ modules })`.
 *
 * The module derives the review queue from the open document: comments with their replies, and
 * tracked changes in the body, headers, footers, and styles. With it, `getReviewItems()` returns
 * that queue, and Next change, Previous change, Accept all, and Reject all act on it.
 *
 * @example
 * ```ts
 * const editor = createDocxEditor({ modules: [createReviewModule()] });
 * ```
 *
 * @public
 */
export function createReviewModule(options: ReviewModuleOptions = {}): EditorModule {
  const requested = options.displayModes;
  const displayModes = requested
    ? DEFAULT_DISPLAY_MODES.filter((mode) => requested.includes(mode))
    : DEFAULT_DISPLAY_MODES;
  const review: ReviewModuleContribution = {
    displayModes,
    collectReviewItems,
    revisionItemsOfParagraph,
  };
  return { id: 'review', review };
}

/** The revisions of the part whose every range starts and ends in the paragraph. */
function revisionItemsOfParagraph(
  part: OoxmlPart,
  paragraphId: string
): readonly ReviewRevisionItem[] {
  return revisionItemsOf(part).filter(
    (item) =>
      item.ranges.length > 0 &&
      item.ranges.every(
        (range) => range.start.paragraphId === paragraphId && range.end.paragraphId === paragraphId
      )
  );
}
