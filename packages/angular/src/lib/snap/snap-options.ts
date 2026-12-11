// The `snap` input of the Angular adapter: its public options, the defaults, the input transform,
// and the conversion of the pixel threshold to the points of the engine snap query.
import type { DrawingColumnGrid, DrawingSnapOptions } from '@docx-editor.dev/core';

/**
 * Which targets a moved floating box and a dropped text block snap to, and how near they must
 * be. Each field that you leave out keeps its default.
 *
 * @example
 * ```html
 * <docx-editor [snap]="{ columnGrid: { columns: 12, gutterPt: 12 } }" />
 * ```
 *
 * @public
 */
export interface DocxEditorSnapOptions {
  /** Snap to the tops and bottoms of body text lines. Defaults to `true`. */
  readonly lines?: boolean;
  /** Snap to the edges and centers of the other floating boxes on the page. Defaults to `true`. */
  readonly objects?: boolean;
  /** Snap to the page edges, the margin edges, the page center, and the column edges. Defaults to `true`. */
  readonly page?: boolean;
  /** Snap to the drawing grid that the document sets, if any. Defaults to `true`. */
  readonly drawingGrid?: boolean;
  /** A column grid over the margin box of each page. Defaults to `null`, no column grid. */
  readonly columnGrid?: DrawingColumnGrid | null;
  /**
   * The largest snap distance, in CSS pixels on the screen. The distance stays the same at
   * each zoom. Defaults to `6`.
   */
  readonly thresholdPx?: number;
}

/** The value of a `snap` input. @public */
export type DocxEditorSnapInput = boolean | DocxEditorSnapOptions | null | undefined;

/** The `snap` options with every field set. @public */
export type DocxEditorResolvedSnapOptions = Readonly<Required<DocxEditorSnapOptions>>;

/** The default snap distance, in CSS pixels. @internal */
export const DEFAULT_SNAP_THRESHOLD_PX = 6;

/** Lines, objects, page, and the drawing grid on; the column grid off. @internal */
export const DEFAULT_SNAP_OPTIONS: DocxEditorResolvedSnapOptions = Object.freeze({
  lines: true,
  objects: true,
  page: true,
  drawingGrid: true,
  columnGrid: null,
  thresholdPx: DEFAULT_SNAP_THRESHOLD_PX,
});

/** CSS pixels per point at zoom 1. */
const PAINT_SCALE_AT_ZOOM_1 = 96 / 72;

function flag(value: unknown, fallback: boolean): boolean {
  return typeof value === 'boolean' ? value : fallback;
}

/**
 * The transform of a `snap` input. `false` turns snapping off and gives `null`. `true`, `null`,
 * and `undefined` give the defaults. An options object sets the fields that it has. A threshold
 * that is not a finite number of zero or more keeps the default.
 *
 * @public
 */
export function snapOption(value: DocxEditorSnapInput): DocxEditorResolvedSnapOptions | null {
  if (value === false) return null;
  if (value === true || value === null || value === undefined || typeof value !== 'object') {
    return DEFAULT_SNAP_OPTIONS;
  }
  const threshold = value.thresholdPx;
  return Object.freeze({
    lines: flag(value.lines, DEFAULT_SNAP_OPTIONS.lines),
    objects: flag(value.objects, DEFAULT_SNAP_OPTIONS.objects),
    page: flag(value.page, DEFAULT_SNAP_OPTIONS.page),
    drawingGrid: flag(value.drawingGrid, DEFAULT_SNAP_OPTIONS.drawingGrid),
    columnGrid: value.columnGrid && typeof value.columnGrid === 'object' ? value.columnGrid : null,
    thresholdPx:
      typeof threshold === 'number' && Number.isFinite(threshold) && threshold >= 0
        ? threshold
        : DEFAULT_SNAP_THRESHOLD_PX,
  });
}

/**
 * The engine snap options for `options` at the paint scale of the surface (CSS pixels per
 * point). The pixel threshold becomes points, so the snap distance on the screen does not
 * change with the zoom. A paint scale that is not a positive finite number counts as zoom 1.
 *
 * @internal
 */
export function snapOptionsInPoints(
  options: DocxEditorResolvedSnapOptions,
  paintScale: number,
  bypass = false
): DrawingSnapOptions {
  const scale = Number.isFinite(paintScale) && paintScale > 0 ? paintScale : PAINT_SCALE_AT_ZOOM_1;
  return {
    lines: options.lines,
    objects: options.objects,
    page: options.page,
    drawingGrid: options.drawingGrid,
    columnGrid: options.columnGrid,
    thresholdPt: options.thresholdPx / scale,
    bypass,
  };
}
