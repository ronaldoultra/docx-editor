// The painted column grid (`report-designer-snap-grid` task 1.2, design D2).
//
// DOM-free: a small fake document records the elements, their attributes, and their inline
// styles. The tests pin the element count, the furniture attributes, the margin box, that the
// painted lines are the snap points, and the paint-reuse key.

import { describe, expect, test } from 'bun:test';
import type { DrawingColumnGrid } from '../../contracts/drawing-snap.ts';
import type { PageRecord } from '../../layout/semantic-records.ts';
import { clampSnapOptions, snapTargetsOfPage } from '../../layout/snap-targets.ts';
import { NO_DRAWING_GRID } from '../../store/package/drawing-grid.ts';
import { columnGridPaintKey, paintColumnGridLayer } from '../semantic-paint-column-grid.ts';

interface FakeElement {
  readonly tagName: string;
  className: string;
  readonly dataset: Record<string, string>;
  readonly attributes: Map<string, string>;
  readonly style: Record<string, string>;
  readonly children: FakeElement[];
  setAttribute(name: string, value: string): void;
  append(...children: FakeElement[]): void;
}

function fakeDocument(): Document {
  return {
    createElement(tagName: string): FakeElement {
      const element: FakeElement = {
        tagName: tagName.toUpperCase(),
        className: '',
        dataset: {},
        attributes: new Map(),
        style: {},
        children: [],
        setAttribute(name, value) {
          element.attributes.set(name, value);
        },
        append(...children) {
          element.children.push(...children);
        },
      };
      return element;
    },
  } as unknown as Document;
}

// A Letter page with 1 in margins: a margin box of 468 pt × 648 pt at (72, 72).
function page(): PageRecord {
  return {
    index: 0,
    box: { x: 0, y: 0, width: 612, height: 792 },
    contentBox: { x: 72, y: 72, width: 468, height: 648 },
  } as unknown as PageRecord;
}

const GRID: DrawingColumnGrid = { columns: 12, gutterPt: 12, rowPitchPt: 18 };
const SCALE = 96 / 72;

function paint(grid: DrawingColumnGrid | null, scale = SCALE): FakeElement | null {
  return paintColumnGridLayer(fakeDocument(), page(), grid, scale) as unknown as FakeElement;
}

const pxOf = (value: string | undefined): number => Number.parseFloat(value ?? 'NaN');

describe('paintColumnGridLayer', () => {
  test('12 columns give 24 column elements and one row element in the margin box', () => {
    const layer = paint(GRID)!;
    const columns = layer.children.filter((child) => child.className === 'docx-column-grid-column');
    const rows = layer.children.filter((child) => child.className === 'docx-column-grid-rows');
    expect(columns).toHaveLength(24);
    expect(rows).toHaveLength(1);
    expect(layer.children).toHaveLength(25);
    expect(pxOf(layer.style.left)).toBeCloseTo(72 * SCALE, 6);
    expect(pxOf(layer.style.top)).toBeCloseTo(72 * SCALE, 6);
    expect(pxOf(layer.style.width)).toBeCloseTo(468 * SCALE, 6);
    expect(pxOf(layer.style.height)).toBeCloseTo(648 * SCALE, 6);
    expect(rows[0]!.style.backgroundImage).toContain('repeating-linear-gradient');
    expect(rows[0]!.style.backgroundImage).toContain(`${18 * SCALE}px`);
  });

  test('the layer is furniture', () => {
    const layer = paint(GRID)!;
    expect(layer.className).toBe('docx-column-grid');
    expect(layer.dataset.docxMarker).toBe('');
    expect(layer.attributes.get('aria-hidden')).toBe('true');
    expect(layer.attributes.get('contenteditable')).toBe('false');
    expect(layer.style.pointerEvents).toBe('none');
  });

  test('no row pitch paints no row element', () => {
    const layer = paint({ columns: 12, gutterPt: 12 })!;
    expect(layer.children).toHaveLength(24);
  });

  test('40 columns paint the lines of 24 columns', () => {
    const layer = paint({ columns: 40, gutterPt: 12 })!;
    expect(layer.children).toHaveLength(48);
  });

  test('no grid paints no layer', () => {
    expect(paint(null)).toBeNull();
  });

  test('each painted column line is a snap point', () => {
    for (const scale of [1, 1.5]) {
      const layer = paint(GRID, scale)!;
      const snap = snapTargetsOfPage(
        page(),
        clampSnapOptions({
          lines: false,
          objects: false,
          page: false,
          drawingGrid: false,
          columnGrid: GRID,
          thresholdPt: 6,
        }),
        NO_DRAWING_GRID
      );
      const snapPoints = snap.gridX.flatMap((grid) =>
        Array.from(
          { length: grid.maxIndex! - grid.minIndex! + 1 },
          (_, index) => grid.originPt + (grid.minIndex! + index) * grid.spacingPt
        )
      );
      // A painted line in page points: the layer offset plus the line offset.
      const painted = layer.children
        .filter((child) => child.className === 'docx-column-grid-column')
        .map((child) => (pxOf(layer.style.left) + pxOf(child.style.left)) / scale);
      expect(painted).toHaveLength(snapPoints.length);
      painted.forEach((position, index) => expect(position).toBeCloseTo(snapPoints[index]!, 6));
    }
  });
});

describe('columnGridPaintKey', () => {
  test('a change of the grid changes the key', () => {
    const keys = new Set([
      columnGridPaintKey(null),
      columnGridPaintKey(GRID),
      columnGridPaintKey({ ...GRID, columns: 6 }),
      columnGridPaintKey({ ...GRID, gutterPt: 6 }),
      columnGridPaintKey({ columns: 12, gutterPt: 12 }),
    ]);
    expect(keys.size).toBe(5);
    expect(columnGridPaintKey(GRID)).toBe(columnGridPaintKey({ ...GRID }));
  });
});
