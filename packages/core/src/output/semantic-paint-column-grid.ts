// The painted column grid of the template design view (`report-designer-snap-grid` design D2).
//
// One layer for each page, over the margin box and under the document content. The lines
// come from `columnGridLines`, the function that also gives the snap points, so a box that
// snaps to a column lands on a painted line. The layer is furniture: `contenteditable=false`,
// `data-docx-marker`, `aria-hidden`, and `pointer-events: none`, so selection, the clipboard,
// save, and export never see it.
//
// The cost is fixed for each page. Columns paint as one element for each column start and
// each column end, at most 48 after the clamp. Rows paint as one element with a repeating
// gradient, because a 1 pt row pitch would give hundreds of row elements. The gradient takes
// only numbers that the engine computed.

import type { DrawingColumnGrid } from '../contracts/drawing-snap.ts';
import { columnGridLines, type PageRecord } from '@docx-editor.dev/core/layout';

/** The ink of a grid line. The token is in the core stylesheet. */
const GRID_INK = 'var(--doc-design-grid)';

/** A key for the paint-reuse cache: a different grid must rebuild the pages. */
export function columnGridPaintKey(grid: DrawingColumnGrid | null | undefined): string {
  if (!grid) return '';
  return `grid:${grid.columns}:${grid.gutterPt}:${grid.rowPitchPt ?? ''}`;
}

function gridElement(document: Document, className: string): HTMLElement {
  const element = document.createElement('div');
  element.className = className;
  element.style.position = 'absolute';
  element.style.pointerEvents = 'none';
  return element;
}

function px(value: number): string {
  return `${Number.isFinite(value) ? value : 0}px`;
}

/**
 * The grid layer of `page`, or null when there is no grid or the grid has no line to paint.
 * The layer covers the margin box, in sheet pixels at `scale`.
 */
export function paintColumnGridLayer(
  document: Document,
  page: PageRecord,
  grid: DrawingColumnGrid | null | undefined,
  scale: number
): HTMLElement | null {
  const margin = page.contentBox;
  // Layer-local points: the snap points are the same lines, offset by the margin.
  const lines = columnGridLines({ x: 0, y: 0, width: margin.width }, grid);
  if (lines === null || (lines.columns === null && lines.rows === null)) return null;
  const layer = gridElement(document, 'docx-column-grid');
  layer.dataset.docxMarker = '';
  layer.setAttribute('contenteditable', 'false');
  layer.setAttribute('aria-hidden', 'true');
  layer.style.left = px((margin.x - page.box.x) * scale);
  layer.style.top = px((margin.y - page.box.y) * scale);
  layer.style.width = px(margin.width * scale);
  layer.style.height = px(margin.height * scale);
  if (lines.columns !== null) {
    for (const [edge, progression] of [
      ['start', lines.columns.starts],
      ['end', lines.columns.ends],
    ] as const) {
      for (let index = 0; index < progression.count; index += 1) {
        const line = gridElement(document, 'docx-column-grid-column');
        line.dataset.gridEdge = edge;
        line.style.left = px((progression.startPt + index * progression.stepPt) * scale);
        line.style.top = '0px';
        line.style.width = '1px';
        line.style.height = '100%';
        line.style.background = GRID_INK;
        layer.append(line);
      }
    }
  }
  if (lines.rows !== null) {
    const rows = gridElement(document, 'docx-column-grid-rows');
    const step = px(lines.rows.stepPt * scale);
    rows.style.inset = '0px';
    rows.style.backgroundImage = `repeating-linear-gradient(to bottom, ${GRID_INK} 0px, ${GRID_INK} 1px, transparent 1px, transparent ${step})`;
    layer.append(rows);
  }
  return layer;
}
