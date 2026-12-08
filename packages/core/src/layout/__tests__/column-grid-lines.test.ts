// The column grid lines (`report-designer-snap-grid` task 1.1, design D1).
//
// The snap targets and the painted grid read one pure function. These tests pin its
// progressions, its clamp, and that the snap progressions are the same lines.

import { describe, expect, test } from 'bun:test';
import type { DrawingColumnGrid } from '../../contracts/drawing-snap.ts';
import { columnGridLines } from '../column-grid-lines.ts';
import type { PageRecord } from '../semantic-records.ts';
import { clampSnapOptions, snapTargetsOfPage } from '../snap-targets.ts';
import { NO_DRAWING_GRID } from '../../store/package/drawing-grid.ts';

// A Letter page with 1 in margins: a margin box of 468 pt × 648 pt at (72, 72).
const MARGIN_BOX = { x: 72, y: 72, width: 468 };

function page(): PageRecord {
  return {
    box: { x: 0, y: 0, width: 612, height: 792 },
    contentBox: { x: 72, y: 72, width: 468, height: 648 },
  } as unknown as PageRecord;
}

function snapGrids(grid: DrawingColumnGrid) {
  const options = clampSnapOptions({
    lines: false,
    objects: false,
    page: false,
    drawingGrid: false,
    columnGrid: grid,
    thresholdPt: 6,
  });
  return snapTargetsOfPage(page(), options, NO_DRAWING_GRID);
}

describe('columnGridLines', () => {
  test('12 columns with a row pitch give column starts, column ends, and rows', () => {
    const lines = columnGridLines(MARGIN_BOX, { columns: 12, gutterPt: 12, rowPitchPt: 18 });
    // (468 - 11 * 12) / 12 = 28 pt of column, and a step of 40 pt.
    expect(lines).toEqual({
      grid: { columns: 12, gutterPt: 12, rowPitchPt: 18 },
      columns: {
        starts: { startPt: 72, stepPt: 40, count: 12 },
        ends: { startPt: 100, stepPt: 40, count: 12 },
      },
      rows: { startPt: 72, stepPt: 18 },
    });
  });

  test('no row pitch gives no rows', () => {
    const lines = columnGridLines(MARGIN_BOX, { columns: 12, gutterPt: 12 });
    expect(lines?.rows).toBeNull();
    expect(lines?.columns?.starts.count).toBe(12);
  });

  test('40 columns clamp to 24, and a negative gutter clamps to 0', () => {
    const lines = columnGridLines(MARGIN_BOX, { columns: 40, gutterPt: -5, rowPitchPt: 0 });
    expect(lines?.grid).toEqual({ columns: 24, gutterPt: 0, rowPitchPt: 1 });
    expect(lines?.columns?.starts).toEqual({ startPt: 72, stepPt: 19.5, count: 24 });
    expect(lines?.columns?.ends).toEqual({ startPt: 91.5, stepPt: 19.5, count: 24 });
    expect(lines?.rows).toEqual({ startPt: 72, stepPt: 1 });
  });

  test('gutters wider than the box give no columns', () => {
    const lines = columnGridLines({ x: 0, y: 0, width: 100 }, { columns: 24, gutterPt: 72 });
    expect(lines?.columns).toBeNull();
  });

  test('no grid gives no lines', () => {
    expect(columnGridLines(MARGIN_BOX, null)).toBeNull();
    expect(columnGridLines(MARGIN_BOX, undefined)).toBeNull();
  });
});

describe('the snap points are the grid lines', () => {
  const grids: readonly DrawingColumnGrid[] = [
    { columns: 12, gutterPt: 12, rowPitchPt: 18 },
    { columns: 12, gutterPt: 12 },
    { columns: 40, gutterPt: -5, rowPitchPt: 2000 },
  ];
  for (const grid of grids) {
    test(`${JSON.stringify(grid)}`, () => {
      const lines = columnGridLines(MARGIN_BOX, grid)!;
      const targets = snapGrids(grid);
      const columns = lines.columns!;
      expect(targets.gridX).toEqual(
        [columns.starts, columns.ends].map((progression) => ({
          originPt: progression.startPt,
          spacingPt: progression.stepPt,
          minIndex: 0,
          maxIndex: progression.count - 1,
        }))
      );
      expect(targets.gridY).toEqual(
        lines.rows
          ? [{ originPt: lines.rows.startPt, spacingPt: lines.rows.stepPt, minIndex: 0 }]
          : []
      );
    });
  }
});
