// Text boxes in the PDF: the shape (fill, outline, shadow), then the story inside it.
//
// Mirrors `output/semantic-paint-textbox.ts`. The shape turns about the extent centre; the
// story paints in its content box, clipped to it unless DrawingML lets the text overflow,
// and turned about the published pivot when its text turns.

import type { AnchoredDrawingRecord, InlineDrawingRecord } from '../layout/drawing-layout.ts';
import type { TextboxStoryLayout } from '../layout/textbox-story-layout.ts';
import { paintBlocks } from './pdf-paint-blocks.ts';
import { pdfColor, type PdfOrigin, type PdfPaintContext } from './pdf-paint-context.ts';

/** Thinnest outline a viewer still shows, in points. */
const MIN_STROKE_PT = 0.5;
/** Bound on outline polygon points, which come from the file. */
const MAX_POLYGON_POINTS = 4096;

interface Extent {
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
}

/** Trace the shape edge, shrunk by `inset`, as the current path. */
function traceShape(
  doc: PDFKit.PDFDocument,
  story: TextboxStoryLayout,
  extent: Extent,
  inset: number
): void {
  const left = extent.x + inset;
  const top = extent.y + inset;
  const width = Math.max(0, extent.width - 2 * inset);
  const height = Math.max(0, extent.height - 2 * inset);
  const outline = story.outline;
  if (!outline) {
    doc.rect(left, top, width, height);
    return;
  }
  if (outline.kind === 'ellipse') {
    doc.ellipse(left + width / 2, top + height / 2, width / 2, height / 2);
    return;
  }
  if (outline.kind === 'roundRect') {
    const shorter = Math.min(extent.width, extent.height);
    const radius = Math.min(Math.max(0, outline.arc * shorter - inset), width / 2, height / 2);
    doc.roundedRect(left, top, width, height, radius);
    return;
  }
  let budget = MAX_POLYGON_POINTS;
  for (const points of outline.subpaths) {
    if (points.length === 0 || budget <= 0) continue;
    points.slice(0, budget).forEach((point, index) => {
      const x = left + point.x * width;
      const y = top + point.y * height;
      if (index === 0) doc.moveTo(x, y);
      else doc.lineTo(x, y);
    });
    budget -= points.length;
    doc.closePath();
  }
}

function hasChrome(story: TextboxStoryLayout): boolean {
  return story.fillHex !== null || story.strokeHex !== null;
}

/** Fill and outline the shape once, in the given colors (a shadow passes its own). */
function paintShape(
  ctx: PdfPaintContext,
  story: TextboxStoryLayout,
  extent: Extent,
  fill: string | null,
  stroke: string | null,
  opacity: number
): void {
  const doc = ctx.doc.save();
  if (story.chromeRotationDegrees)
    doc.rotate(story.chromeRotationDegrees, {
      origin: [extent.x + extent.width / 2, extent.y + extent.height / 2],
    });
  if (opacity < 1) doc.opacity(opacity);
  if (fill) {
    traceShape(doc, story, extent, 0);
    doc.fill(fill);
  }
  if (stroke) {
    const width = Math.max(story.strokeWidthPt, MIN_STROKE_PT);
    // A centred outline runs on the edge itself; otherwise it stays inside the box.
    traceShape(doc, story, extent, story.strokeCentered ? 0 : width / 2);
    doc.lineWidth(width);
    if (story.strokeCap) doc.lineCap(story.strokeCap);
    const dash = story.strokeDashPt?.filter((value) => Number.isFinite(value) && value > 0);
    if (dash && dash.length > 0) doc.dash(dash as unknown as number, {}); // pdfkit accepts a dash array.
    doc.stroke(stroke);
  }
  doc.restore();
}

function paintChrome(ctx: PdfPaintContext, story: TextboxStoryLayout, extent: Extent): void {
  if (!hasChrome(story)) return;
  const fill = story.fillHex === null ? null : pdfColor(story.fillHex);
  const stroke = story.strokeHex === null ? null : pdfColor(story.strokeHex);
  const shadow = story.shadow;
  if (shadow && Number.isFinite(shadow.dx) && Number.isFinite(shadow.dy)) {
    const tint = pdfColor(shadow.hex);
    const alpha = Math.min(1, Math.max(0, shadow.alpha));
    // Drawn under the shape, so an obscured shadow shows only outside it, as in Word.
    paintShape(
      ctx,
      story,
      { ...extent, x: extent.x + shadow.dx, y: extent.y + shadow.dy },
      fill || shadow.obscured ? tint : null,
      stroke ? tint : null,
      alpha
    );
  }
  paintShape(ctx, story, extent, fill, stroke, 1);
}

/** Paint a text box drawing: its shape, then its laid-out story. */
export function paintTextbox(
  ctx: PdfPaintContext,
  drawing: InlineDrawingRecord | AnchoredDrawingRecord,
  story: TextboxStoryLayout,
  origin: PdfOrigin
): void {
  const extent: Extent = {
    x: origin.x + drawing.x,
    y: origin.y + drawing.y,
    width: drawing.width,
    height: drawing.height,
  };
  if (!Number.isFinite(extent.x) || !Number.isFinite(extent.y)) return;
  // A box whose shape is a vector preset still describes its fill and outline here, so a
  // preset such as a star paints as its box. Vector shapes are not drawn yet.
  paintChrome(ctx, story, extent);

  const contentX = extent.x + story.contentOffset.x;
  const contentY = extent.y + story.contentOffset.y;
  const doc = ctx.doc.save();
  const turn = story.contentRotation;
  if (turn && Number.isFinite(turn.degrees))
    doc.rotate(turn.degrees, { origin: [extent.x + turn.pivot.x, extent.y + turn.pivot.y] });
  if (!story.overflowVisible)
    doc.rect(contentX, contentY, story.contentWidth, Math.max(0, story.contentHeight)).clip();
  paintBlocks(ctx, story.fragments, { x: contentX, y: contentY });
  doc.restore();
}
