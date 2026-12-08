// The lines of a column grid over one margin box (`report-designer-snap-grid` design D1).
//
// DOM-free and pure. The snap targets and the painted grid both read their positions from
// this function, so the lines a person sees are the points that a box snaps to. Every
// value is clamped first, so no host value sets a loop count or an array size.

import type { DrawingColumnGrid } from '../contracts/drawing-snap.ts';

/** The largest column count. */
export const COLUMN_GRID_MAX_COLUMNS = 24;
const MAX_GUTTER_PT = 72;
const MIN_ROW_PITCH_PT = 1;
const MAX_ROW_PITCH_PT = 720;

/** The points `startPt + i * stepPt`, for every integer `i` from 0 to `count - 1`. */
export interface ColumnGridProgression {
  readonly startPt: number;
  readonly stepPt: number;
  readonly count: number;
}

/** The points `startPt + i * stepPt`, for every integer `i` of 0 or more. */
export interface ColumnGridRows {
  readonly startPt: number;
  readonly stepPt: number;
}

/** The lines of one column grid over one margin box. */
export interface ColumnGridLines {
  /** The clamped grid that gave these lines. */
  readonly grid: DrawingColumnGrid;
  /** The column starts and the column ends, or null when the columns have no width. */
  readonly columns: {
    readonly starts: ColumnGridProgression;
    readonly ends: ColumnGridProgression;
  } | null;
  /** The row lines from the top of the box, or null when the grid has no row pitch. */
  readonly rows: ColumnGridRows | null;
}

/** The box that the grid covers, in any one coordinate space. */
export interface ColumnGridBox {
  readonly x: number;
  readonly y: number;
  readonly width: number;
}

function clampFinite(value: number, min: number, max: number, fallback: number): number {
  if (!Number.isFinite(value)) return fallback;
  return Math.min(Math.max(value, min), max);
}

/**
 * The grid with every value in its range: `columns` 1–24, `gutterPt` 0–72, and `rowPitchPt`
 * 1–720. A value that is not a number gets its smallest value, and a row pitch that is not a
 * number gives no rows. Null when the grid is not an object.
 */
export function clampColumnGrid(
  grid: DrawingColumnGrid | null | undefined
): DrawingColumnGrid | null {
  if (grid === null || grid === undefined || typeof grid !== 'object') return null;
  const columns = Math.round(clampFinite(Number(grid.columns), 1, COLUMN_GRID_MAX_COLUMNS, 1));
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
 * The column and row lines of `grid` over `box`, after the clamp. The columns share the box
 * width less the gutters. Null when the grid is not an object.
 */
export function columnGridLines(
  box: ColumnGridBox,
  grid: DrawingColumnGrid | null | undefined
): ColumnGridLines | null {
  const clamped = clampColumnGrid(grid);
  if (clamped === null) return null;
  const count = clamped.columns;
  const columnWidth = (box.width - (count - 1) * clamped.gutterPt) / count;
  const stepPt = columnWidth + clamped.gutterPt;
  const columns =
    Number.isFinite(columnWidth) && columnWidth > 0 && Number.isFinite(box.x)
      ? {
          starts: { startPt: box.x, stepPt, count },
          ends: { startPt: box.x + columnWidth, stepPt, count },
        }
      : null;
  const rows =
    clamped.rowPitchPt !== undefined && Number.isFinite(box.y)
      ? { startPt: box.y, stepPt: clamped.rowPitchPt }
      : null;
  return { grid: clamped, columns, rows };
}
