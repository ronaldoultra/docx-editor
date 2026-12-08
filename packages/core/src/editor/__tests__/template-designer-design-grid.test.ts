// The design grid of the template designer (`report-designer-snap-grid` task 1.3, design D3).
//
// DOM-free: the grid state of the surface and the designer facade. The Angular spec
// `template-design-grid.spec.ts` checks the painted grid on a real surface.

import { describe, expect, test } from 'bun:test';
import type { DrawingColumnGrid } from '../../contracts/drawing-snap.ts';
import type { PaginatedSurface } from '../paginated-surface-contract.ts';
import { createSurfaceTemplateDesign } from '../surface-template-design.ts';
import { createTemplateDesigner, type TemplateDesignerHost } from '../template-designer.ts';

const GRID: DrawingColumnGrid = { columns: 12, gutterPt: 12, rowPitchPt: 18 };

function design() {
  const calls = { flushes: 0, repaints: 0 };
  const state = createSurfaceTemplateDesign(
    null,
    () => (calls.flushes += 1),
    () => (calls.repaints += 1)
  );
  return { state, calls };
}

describe('the surface design grid', () => {
  test('a new surface shows no grid', () => {
    const { state } = design();
    expect(state.grid()).toBeNull();
    expect(state.surfaceMembers.designGrid()).toBeNull();
  });

  test('show and hide repaint once for each change', () => {
    const { state, calls } = design();
    state.surfaceMembers.setDesignGrid(GRID);
    expect(state.grid()).toEqual(GRID);
    expect(calls.repaints).toBe(1);
    // The same values do not repaint, even in a new object.
    state.surfaceMembers.setDesignGrid({ ...GRID });
    expect(calls.repaints).toBe(1);
    state.surfaceMembers.setDesignGrid(null);
    expect(state.grid()).toBeNull();
    expect(calls.repaints).toBe(2);
    expect(calls.flushes).toBe(2);
  });

  test('the grid is clamped as the snap grid is', () => {
    const { state } = design();
    state.surfaceMembers.setDesignGrid({ columns: 40, gutterPt: -3 });
    expect(state.grid()).toEqual({ columns: 24, gutterPt: 0 });
  });

  test('the grid is independent of the design view', () => {
    const { state } = design();
    state.surfaceMembers.setDesignGrid(GRID);
    state.set(null);
    expect(state.grid()).toEqual(GRID);
  });
});

describe('TemplateDesigner.setDesignGrid', () => {
  test('false with no surface', async () => {
    const designer = await createTemplateDesigner({ surface: null } as TemplateDesignerHost);
    expect(designer.setDesignGrid(GRID)).toBe(false);
    expect(designer.setDesignGrid(null)).toBe(false);
  });

  test('sets the grid on the current surface only', async () => {
    const shown: (DrawingColumnGrid | null)[] = [];
    const surface = {
      setDesignGrid: (grid: DrawingColumnGrid | null) => shown.push(grid),
    } as unknown as PaginatedSurface;
    const host: { surface: PaginatedSurface | null } = { surface };
    const designer = await createTemplateDesigner(host as TemplateDesignerHost);
    expect(designer.setDesignGrid(GRID)).toBe(true);
    expect(designer.setDesignGrid(null)).toBe(true);
    expect(shown).toEqual([GRID, null]);
  });
});
