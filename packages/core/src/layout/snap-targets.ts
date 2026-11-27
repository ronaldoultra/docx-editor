// The snap targets of one laid-out page: the fixed positions that a moving floating box can
// align with. DOM-free. Every position is in points from the top-left corner of the page box,
// the space of the public `snapDrawingBox` query.
//
// Grid points are not listed here. A grid is an arithmetic progression, and the solver finds the
// nearest point by arithmetic, so no file value or host value sets a loop count or an array size.

import type {
  DrawingColumnGrid,
  DrawingSnapOptions,
  DrawingSnapTargetKind,
} from '../contracts/drawing-snap.ts';
import type { DrawingGridSettings } from '../store/package/drawing-grid.ts';
import type { AnchoredDrawingRecord } from './drawing-layout.ts';
import type { LayoutBox, PageRecord } from './semantic-records.ts';

/** One target position on one axis, with the span that it covers on the other axis. */
export interface SnapTarget {
  readonly positionPt: number;
  readonly fromPt: number;
  readonly toPt: number;
  readonly kind: Exclude<DrawingSnapTargetKind, 'grid'>;
}

/**
 * The points `originPt + i * spacingPt` on one axis, for every integer `i` in
 * `minIndex`–`maxIndex`. A missing bound means no bound on that side.
 */
export interface SnapGrid {
  readonly originPt: number;
  readonly spacingPt: number;
  readonly minIndex?: number;
  readonly maxIndex?: number;
}

/** The targets and grids of one page, per axis. */
export interface PageSnapTargets {
  readonly x: readonly SnapTarget[];
  readonly y: readonly SnapTarget[];
  readonly gridX: readonly SnapGrid[];
  readonly gridY: readonly SnapGrid[];
}

const MAX_COLUMNS = 24;
const MAX_GUTTER_PT = 72;
const MIN_ROW_PITCH_PT = 1;
const MAX_ROW_PITCH_PT = 720;
const MAX_THRESHOLD_PT = 72;

function clampFinite(value: number, min: number, max: number, fallback: number): number {
  if (!Number.isFinite(value)) return fallback;
  return Math.min(Math.max(value, min), max);
}

function clampColumnGrid(grid: DrawingColumnGrid | null | undefined): DrawingColumnGrid | null {
  if (grid === null || grid === undefined || typeof grid !== 'object') return null;
  const columns = Math.round(clampFinite(Number(grid.columns), 1, MAX_COLUMNS, 1));
  const gutterPt = clampFinite(Number(grid.gutterPt), 0, MAX_GUTTER_PT, 0);
  if (grid.rowPitchPt === undefined) return { columns, gutterPt };
  const pitch = Number(grid.rowPitchPt);
  if (!Number.isFinite(pitch)) return { columns, gutterPt };
  return {
    columns,
    gutterPt,
    rowPitchPt: Math.min(Math.max(pitch, MIN_ROW_PITCH_PT), MAX_ROW_PITCH_PT),
  };
}

/**
 * The options with every value in its range: `columns` 1–24, `gutterPt` 0–72, `rowPitchPt`
 * 1–720, and `thresholdPt` 0–72. A value that is not a number gets its smallest value.
 */
export function clampSnapOptions(options: DrawingSnapOptions): DrawingSnapOptions {
  return {
    lines: options.lines === true,
    objects: options.objects === true,
    page: options.page === true,
    drawingGrid: options.drawingGrid === true,
    columnGrid: clampColumnGrid(options.columnGrid),
    thresholdPt: clampFinite(Number(options.thresholdPt), 0, MAX_THRESHOLD_PT, 0),
    bypass: options.bypass === true,
  };
}

/** The axis-aligned bounds of a drawing, in page-content coordinates, rotation included. */
function drawingBounds(drawing: AnchoredDrawingRecord): LayoutBox {
  const degrees = drawing.transform.rotationDegrees;
  if (!Number.isFinite(degrees) || degrees % 180 === 0) {
    return { x: drawing.x, y: drawing.y, width: drawing.width, height: drawing.height };
  }
  const radians = (degrees * Math.PI) / 180;
  const cos = Math.abs(Math.cos(radians));
  const sin = Math.abs(Math.sin(radians));
  const width = drawing.width * cos + drawing.height * sin;
  const height = drawing.width * sin + drawing.height * cos;
  const centerX = drawing.x + drawing.width / 2;
  const centerY = drawing.y + drawing.height / 2;
  return { x: centerX - width / 2, y: centerY - height / 2, width, height };
}

function finiteBox(box: LayoutBox): boolean {
  return (
    Number.isFinite(box.x) &&
    Number.isFinite(box.y) &&
    Number.isFinite(box.width) &&
    Number.isFinite(box.height)
  );
}

function lineTargets(page: PageRecord, dx: number, dy: number, y: SnapTarget[]): void {
  for (const fragment of page.fragments) {
    if (fragment.kind !== 'paragraph' || fragment.outOfFlow) continue;
    for (const line of fragment.lines) {
      if (!finiteBox(line.box)) continue;
      const fromPt = line.box.x + dx;
      const toPt = fromPt + line.box.width;
      y.push({ positionPt: line.box.y + dy, fromPt, toPt, kind: 'line' });
      y.push({ positionPt: line.box.y + line.box.height + dy, fromPt, toPt, kind: 'line' });
    }
  }
}

function objectTargets(
  page: PageRecord,
  dx: number,
  dy: number,
  excludeDrawingNodeId: string | undefined,
  x: SnapTarget[],
  y: SnapTarget[]
): void {
  for (const drawing of page.anchoredDrawings ?? []) {
    if (drawing.drawingNodeId === excludeDrawingNodeId) continue;
    const bounds = drawingBounds(drawing);
    if (!finiteBox(bounds)) continue;
    const left = bounds.x + dx;
    const top = bounds.y + dy;
    const right = left + bounds.width;
    const bottom = top + bounds.height;
    for (const positionPt of [left, left + bounds.width / 2, right]) {
      x.push({ positionPt, fromPt: top, toPt: bottom, kind: 'object' });
    }
    for (const positionPt of [top, top + bounds.height / 2, bottom]) {
      y.push({ positionPt, fromPt: left, toPt: right, kind: 'object' });
    }
  }
}

function pageTargets(page: PageRecord, dx: number, dy: number, x: SnapTarget[], y: SnapTarget[]) {
  const { width, height } = page.box;
  const margin = page.contentBox;
  const xs = [0, dx, width / 2, dx + margin.width, width];
  const ys = [0, dy, height / 2, dy + margin.height, height];
  for (const separator of page.columnSeparators ?? []) {
    if (finiteBox(separator)) xs.push(separator.x + separator.width / 2 + dx);
  }
  for (const positionPt of xs) x.push({ positionPt, fromPt: 0, toPt: height, kind: 'page' });
  for (const positionPt of ys) y.push({ positionPt, fromPt: 0, toPt: width, kind: 'page' });
}

function drawingGridsOf(
  dx: number,
  dy: number,
  grid: DrawingGridSettings,
  gridX: SnapGrid[],
  gridY: SnapGrid[]
): void {
  const originX = grid.originAtMargins ? dx : grid.horizontalOriginPt;
  const originY = grid.originAtMargins ? dy : grid.verticalOriginPt;
  if (grid.horizontalSpacingPt !== null) {
    gridX.push({ originPt: originX, spacingPt: grid.horizontalSpacingPt });
  }
  if (grid.verticalSpacingPt !== null) {
    gridY.push({ originPt: originY, spacingPt: grid.verticalSpacingPt });
  }
}

function columnGridsOf(
  page: PageRecord,
  dx: number,
  dy: number,
  columns: DrawingColumnGrid,
  gridX: SnapGrid[],
  gridY: SnapGrid[]
): void {
  const margin = page.contentBox;
  const count = columns.columns;
  const columnWidth = (margin.width - (count - 1) * columns.gutterPt) / count;
  if (Number.isFinite(columnWidth) && columnWidth > 0) {
    const spacingPt = columnWidth + columns.gutterPt;
    const left = dx;
    // Column starts, then column ends: two progressions with the same step.
    gridX.push({ originPt: left, spacingPt, minIndex: 0, maxIndex: count - 1 });
    gridX.push({ originPt: left + columnWidth, spacingPt, minIndex: 0, maxIndex: count - 1 });
  }
  if (columns.rowPitchPt !== undefined) {
    gridY.push({ originPt: dy, spacingPt: columns.rowPitchPt, minIndex: 0 });
  }
}

/**
 * The snap targets of `page` that `options` turns on. The drawing `excludeDrawingNodeId` gives
 * no targets. `options` must already be clamped with {@link clampSnapOptions}.
 */
export function snapTargetsOfPage(
  page: PageRecord,
  options: DrawingSnapOptions,
  drawingGrid: DrawingGridSettings,
  excludeDrawingNodeId?: string
): PageSnapTargets {
  const x: SnapTarget[] = [];
  const y: SnapTarget[] = [];
  const gridX: SnapGrid[] = [];
  const gridY: SnapGrid[] = [];
  const dx = page.contentBox.x - page.box.x;
  const dy = page.contentBox.y - page.box.y;
  if (options.lines) lineTargets(page, dx, dy, y);
  if (options.objects) objectTargets(page, dx, dy, excludeDrawingNodeId, x, y);
  if (options.page) pageTargets(page, dx, dy, x, y);
  if (options.drawingGrid) drawingGridsOf(dx, dy, drawingGrid, gridX, gridY);
  if (options.columnGrid) columnGridsOf(page, dx, dy, options.columnGrid, gridX, gridY);
  return { x, y, gridX, gridY };
}
