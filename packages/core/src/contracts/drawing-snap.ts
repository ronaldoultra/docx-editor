// The drawing snap and text box placement types of the public contract. DOM-free.

/**
 * A box on one page, in points from the top-left corner of the page box.
 * @public
 */
export interface DrawingSnapBox {
  readonly leftPt: number;
  readonly topPt: number;
  readonly widthPt: number;
  readonly heightPt: number;
}

/**
 * The kind of target that a box snaps to.
 *
 * - `object`: an edge or the center of another floating box on the page.
 * - `line`: the top or the bottom of a body text line.
 * - `page`: a page edge, a margin edge, the page center, or a column edge.
 * - `grid`: a point of the Word drawing grid or of the column grid.
 *
 * When two targets are at the same distance, the order above decides.
 * @public
 */
export type DrawingSnapTargetKind = 'object' | 'line' | 'page' | 'grid';

/**
 * A column grid over the margin box of each page. The grid is not painted and is not written
 * to the file. The engine clamps `columns` to 1–24, `gutterPt` to 0–72, and `rowPitchPt`
 * to 1–720.
 * @public
 */
export interface DrawingColumnGrid {
  /** The number of columns. */
  readonly columns: number;
  /** The space between two columns, in points. */
  readonly gutterPt: number;
  /** The distance between two row lines from the top margin, in points. No value gives no row lines. */
  readonly rowPitchPt?: number;
}

/**
 * Which targets a box snaps to, and how near it must be.
 * @public
 */
export interface DrawingSnapOptions {
  /** Snap to the tops and bottoms of body text lines. */
  readonly lines: boolean;
  /** Snap to the edges and centers of the other floating boxes on the page. */
  readonly objects: boolean;
  /** Snap to the page edges, the margin edges, the page center, and the column edges. */
  readonly page: boolean;
  /** Snap to the drawing grid that `settings.xml` sets, if any. */
  readonly drawingGrid: boolean;
  /** The column grid, or `null` for no column grid. */
  readonly columnGrid: DrawingColumnGrid | null;
  /** The largest distance of a snap, in points. The engine clamps it to 0–72. */
  readonly thresholdPt: number;
  /** Do not snap. The box does not move and the result has no guides. A held Alt key sets it. */
  readonly bypass?: boolean;
}

/**
 * One guide line that explains a snap, in points on the page.
 *
 * An `object` guide spans the moving box and the target box. A `line` guide spans the text
 * line and the box. A `page` guide spans the page. A `grid` guide spans only the edge of the
 * moving box.
 * @public
 */
export interface DrawingSnapGuide {
  /** `x` gives a vertical line at `positionPt` from the left. `y` gives a horizontal line. */
  readonly axis: 'x' | 'y';
  /** The position of the line on its axis. */
  readonly positionPt: number;
  /** The start of the line on the other axis. */
  readonly fromPt: number;
  /** The end of the line on the other axis. */
  readonly toPt: number;
  readonly kind: DrawingSnapTargetKind;
}

/**
 * The result of a snap: the snapped box, with the same size as the input box, and one guide
 * for each axis that snapped.
 * @public
 */
export interface DrawingSnapResult {
  readonly box: DrawingSnapBox;
  readonly guides: readonly DrawingSnapGuide[];
}

/**
 * The box that `insertTextBox` with `at` makes at a client point, in points on the page.
 * @public
 */
export interface TextBoxPlacement extends DrawingSnapBox {
  readonly pageIndex: number;
  /** The left edge of the margin box of the page. Subtract it to get a margin-relative left. */
  readonly marginLeftPt: number;
  /** The top edge of the margin box of the page. Subtract it to get a margin-relative top. */
  readonly marginTopPt: number;
}

/**
 * The arguments of `insertTextBox`.
 *
 * Without `at`, the box anchors at the end of the paragraph at the caret, at the column and
 * paragraph origin. With `at`, the box anchors at the body text position under that client
 * point. Its left edge is at the point, its top edge aligns with the top of the nearest line,
 * and the whole box stays on the page. A point that is not on body text refuses the insert.
 *
 * With `position`, the box anchors to the margin (`relativeFrom="margin"` on both axes) at
 * those offsets, with no alignment to a line, and stays on the page. `position` is valid only
 * with `at`, and its values must be finite; otherwise the command is refused with
 * `invalidArgs`. The insert is one undo step.
 *
 * With `fit: 'text'`, the box resizes to fit its text (`a:spAutoFit`): its height follows the
 * text, and it starts at half the width of the page under it. Run `fitTextBoxToText` after
 * the text goes in to set the width. Without `fit`, the box has the fixed default size.
 * @public
 */
export interface InsertTextBoxArgs {
  readonly at?: { readonly clientX: number; readonly clientY: number };
  /** The left and top of the box, in points from the margin box of the page under `at`. */
  readonly position?: { readonly leftPt: number; readonly topPt: number };
  readonly fit?: 'text';
}

/**
 * The drawing snap queries.
 * @public
 */
export interface EditorDrawingSnapQueries {
  /**
   * Snap a box on page `pageIndex` to the targets that `options` turns on. Each axis snaps on
   * its own to the nearest target within the threshold. The box size never changes. The
   * drawing `excludeDrawingNodeId` gives no targets, so a moving box is not its own target.
   */
  snapDrawingBox: {
    pageIndex: number;
    box: DrawingSnapBox;
    excludeDrawingNodeId?: string;
    options: DrawingSnapOptions;
  };
  /**
   * The box that `insertTextBox` with `at` makes at this client point, or `null` where that
   * insert refuses. Pass `fit: 'text'` to plan the box of an insert with `fit: 'text'`. The
   * query changes neither the document nor the selection.
   */
  textBoxPlacement: { clientX: number; clientY: number; fit?: 'text' };
}

/**
 * What each drawing snap query returns.
 * @public
 */
export interface EditorDrawingSnapQueryResults {
  snapDrawingBox: DrawingSnapResult;
  textBoxPlacement: TextBoxPlacement | null;
}
