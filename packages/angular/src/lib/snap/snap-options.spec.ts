// Task 5.1: the `snap` input transform, the defaults, and the px-to-pt conversion.
import { describe, expect, test } from 'vitest';
import {
  DEFAULT_SNAP_OPTIONS,
  snapOption,
  snapOptionsInPoints,
  type DocxEditorSnapOptions,
} from './snap-options';

describe('snapOption', () => {
  test('false turns snapping off', () => {
    expect(snapOption(false)).toBeNull();
  });

  test('true, null, and no value give the defaults', () => {
    for (const value of [true, null, undefined])
      expect(snapOption(value)).toBe(DEFAULT_SNAP_OPTIONS);
    expect(DEFAULT_SNAP_OPTIONS).toEqual({
      lines: true,
      objects: true,
      page: true,
      drawingGrid: true,
      columnGrid: null,
      thresholdPx: 6,
    });
  });

  test('an object sets only the fields that it has', () => {
    const grid = { columns: 12, gutterPt: 12 };
    expect(snapOption({ lines: false, columnGrid: grid })).toEqual({
      ...DEFAULT_SNAP_OPTIONS,
      lines: false,
      columnGrid: grid,
    });
    expect(snapOption({})).toEqual(DEFAULT_SNAP_OPTIONS);
  });

  test('a bad threshold or flag keeps the default', () => {
    for (const thresholdPx of [Number.NaN, Number.POSITIVE_INFINITY, -1]) {
      expect(snapOption({ thresholdPx })!.thresholdPx).toBe(6);
    }
    expect(snapOption({ thresholdPx: 0 })!.thresholdPx).toBe(0);
    const hostile = { objects: 'no', columnGrid: 'grid' } as unknown as DocxEditorSnapOptions;
    expect(snapOption(hostile)).toEqual(DEFAULT_SNAP_OPTIONS);
  });

  test('the result is frozen', () => {
    expect(Object.isFrozen(snapOption({ page: false }))).toBe(true);
  });
});

describe('snapOptionsInPoints', () => {
  test('the pixel threshold becomes points at the paint scale', () => {
    // Zoom 1 paints 4/3 CSS pixels per point; zoom 2 paints twice that.
    expect(snapOptionsInPoints(DEFAULT_SNAP_OPTIONS, 4 / 3).thresholdPt).toBeCloseTo(4.5);
    expect(snapOptionsInPoints(DEFAULT_SNAP_OPTIONS, 8 / 3).thresholdPt).toBeCloseTo(2.25);
  });

  test('a bad paint scale counts as zoom 1', () => {
    for (const scale of [0, -2, Number.NaN]) {
      expect(snapOptionsInPoints(DEFAULT_SNAP_OPTIONS, scale).thresholdPt).toBeCloseTo(4.5);
    }
  });

  test('the flags, the column grid, and the bypass pass through', () => {
    const grid = { columns: 4, gutterPt: 6, rowPitchPt: 18 };
    const options = snapOption({ objects: false, columnGrid: grid })!;
    expect(snapOptionsInPoints(options, 4 / 3, true)).toEqual({
      lines: true,
      objects: false,
      page: true,
      drawingGrid: true,
      columnGrid: grid,
      thresholdPt: 4.5,
      bypass: true,
    });
    expect(snapOptionsInPoints(options, 4 / 3).bypass).toBe(false);
  });
});
