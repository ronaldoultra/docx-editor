// Paragraph and table fragments in the PDF.
//
// Every record inside one story shares one coordinate space: lines, spans, markers, rows,
// cells and the blocks in a cell. Only cell border strokes are cell-local.

import type {
  BlockFragmentRecord,
  LayoutBox,
  ParagraphFragmentRecord,
  TableCellFragmentRecord,
  TableFragmentRecord,
} from '../layout/semantic-records.ts';
import type { ResolvedTableBorderEdge } from '../layout/table-borders.ts';
import {
  fillRect,
  pdfColor,
  strokeLine,
  type PdfOrigin,
  type PdfPaintContext,
} from './pdf-paint-context.ts';
import { paintLine, paintListMarker } from './pdf-paint-text.ts';

/** Recursion bound for nested tables. Layout bounds depth too; this is the paint guard. */
const MAX_TABLE_DEPTH = 64;

function shifted(box: LayoutBox, origin: PdfOrigin): LayoutBox {
  return { x: origin.x + box.x, y: origin.y + box.y, width: box.width, height: box.height };
}

function paintParagraph(
  ctx: PdfPaintContext,
  fragment: ParagraphFragmentRecord,
  origin: PdfOrigin
): void {
  // An out-of-flow fragment without a frame is a section mark or a break placeholder.
  if (fragment.outOfFlow && !fragment.positionedFrame) return;
  const clip = fragment.clipToBox === true;
  if (clip) {
    const box = shifted(fragment.box, origin);
    ctx.doc.save().rect(box.x, box.y, box.width, box.height).clip();
  }
  if (fragment.shading && fragment.shadingBox) {
    const box = shifted(fragment.shadingBox, origin);
    fillRect(ctx, box.x, box.y, box.width, box.height, pdfColor(fragment.shading));
  }
  for (const stroke of fragment.borders ?? []) {
    if (stroke.edge.val === 'none' || stroke.edge.val === 'nil') continue;
    const box = shifted(stroke.box, origin);
    fillRect(ctx, box.x, box.y, box.width, box.height, pdfColor(stroke.edge.color));
  }
  const justify = fragment.alignment === 'both';
  fragment.lines.forEach((line, index) => {
    // Word does not stretch the last line of a paragraph or a line that a break ends.
    const lastLine = index === fragment.lines.length - 1 && fragment.paragraphEnd === true;
    paintLine(
      ctx,
      line,
      origin,
      justify && !lastLine && !line.manualBreakAfter && !line.breakAfter
    );
  });
  if (fragment.marker) paintListMarker(ctx, fragment.marker, fragment.lines[0], origin);
  if (clip) ctx.doc.restore();
}

function edgeDash(edge: ResolvedTableBorderEdge): readonly number[] | undefined {
  if (edge.style === 'dotted') return [edge.widthPt, edge.widthPt * 2];
  if (edge.style === 'dashed') return [edge.widthPt * 4, edge.widthPt * 2];
  return undefined;
}

function paintCellEdge(
  ctx: PdfPaintContext,
  edge: ResolvedTableBorderEdge | undefined,
  from: readonly [number, number],
  to: readonly [number, number]
): void {
  if (!edge || !(edge.widthPt > 0)) return;
  strokeLine(ctx, from, to, edge.widthPt, pdfColor(edge.color), edgeDash(edge));
}

function paintCellBorders(
  ctx: PdfPaintContext,
  cell: TableCellFragmentRecord,
  box: LayoutBox
): void {
  const borders = cell.borders;
  if (!borders) return;
  if (borders.strokes && borders.strokes.length > 0) {
    for (const stroke of borders.strokes) {
      const color = pdfColor(stroke.color);
      if (stroke.cssStyle === 'solid' || !stroke.dashPt) {
        fillRect(ctx, box.x + stroke.x, box.y + stroke.y, stroke.width, stroke.height, color);
        continue;
      }
      const horizontal = stroke.width >= stroke.height;
      const weight = horizontal ? stroke.height : stroke.width;
      const x = box.x + stroke.x;
      const y = box.y + stroke.y;
      strokeLine(
        ctx,
        horizontal ? [x, y + weight / 2] : [x + weight / 2, y],
        horizontal ? [x + stroke.width, y + weight / 2] : [x + weight / 2, y + stroke.height],
        weight,
        color,
        stroke.dashPt
      );
    }
  } else {
    const right = box.x + box.width;
    const bottom = box.y + box.height;
    paintCellEdge(ctx, borders.top, [box.x, box.y], [right, box.y]);
    paintCellEdge(ctx, borders.bottom, [box.x, bottom], [right, bottom]);
    paintCellEdge(ctx, borders.left, [box.x, box.y], [box.x, bottom]);
    paintCellEdge(ctx, borders.right, [right, box.y], [right, bottom]);
  }
  // Diagonal end points are cell-local, like the strokes.
  for (const diagonal of borders.diagonals ?? []) {
    if (!(diagonal.widthPt > 0)) continue;
    const width = diagonal.widthPt;
    const dash =
      diagonal.cssStyle === 'dotted'
        ? [width, width * 2]
        : diagonal.cssStyle === 'dashed'
          ? [width * 4, width * 2]
          : undefined;
    ctx.doc.save().rect(box.x, box.y, box.width, box.height).clip();
    strokeLine(
      ctx,
      [box.x + diagonal.x1, box.y + diagonal.y1],
      [box.x + diagonal.x2, box.y + diagonal.y2],
      width,
      pdfColor(diagonal.color),
      dash
    );
    ctx.doc.restore();
  }
}

function paintTable(
  ctx: PdfPaintContext,
  fragment: TableFragmentRecord,
  origin: PdfOrigin,
  depth: number
): void {
  if (depth > MAX_TABLE_DEPTH) return;
  for (const row of fragment.rows) {
    if (row.spacingShading) {
      const box = shifted(row.box, origin);
      fillRect(ctx, box.x, box.y, box.width, box.height, pdfColor(row.spacingShading.fill));
    }
    for (const cell of row.cells) {
      if (cell.paintInert) continue;
      const box = shifted(cell.box, origin);
      if (cell.shading) fillRect(ctx, box.x, box.y, box.width, box.height, pdfColor(cell.shading));
    }
    for (const cell of row.cells) {
      if (cell.paintInert) continue;
      paintBlocks(ctx, cell.blocks, origin, depth + 1);
    }
    for (const cell of row.cells) {
      if (cell.paintInert) continue;
      paintCellBorders(ctx, cell, shifted(cell.box, origin));
    }
  }
}

/** Paint block fragments of one story at `origin`. */
export function paintBlocks(
  ctx: PdfPaintContext,
  blocks: readonly BlockFragmentRecord[],
  origin: PdfOrigin,
  depth = 0
): void {
  for (const block of blocks) {
    if (block.kind === 'paragraph') paintParagraph(ctx, block, origin);
    else paintTable(ctx, block, origin, depth);
  }
}
