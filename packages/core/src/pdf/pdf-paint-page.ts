// One sheet of the PDF, in the paint order of the editor's page:
// back page border, header and footer, behind-text drawings, body, notes, in-front
// drawings, front page border.

import { headerFooterAnchoredDrawingOrigin } from '../layout/header-footer-drawing-origin.ts';
import type { AnchoredDrawingRecord } from '../layout/drawing-layout.ts';
import type {
  HeaderFooterStoryRecord,
  NoteAreaRecord,
  PageBorderFrameRecord,
  PageRecord,
} from '../layout/semantic-records.ts';
import { paintBlocks } from './pdf-paint-blocks.ts';
import { anchoredLayer, paintDrawing } from './pdf-paint-drawings.ts';
import {
  fillRect,
  pdfColor,
  strokeLine,
  type PdfOrigin,
  type PdfPaintContext,
} from './pdf-paint-context.ts';

function paintPageBorders(
  ctx: PdfPaintContext,
  frame: PageBorderFrameRecord | undefined,
  zOrder: 'front' | 'back'
): void {
  if (!frame || frame.zOrder !== zOrder) return;
  for (const stroke of frame.strokes) {
    if (stroke.edge.val === 'none' || stroke.edge.val === 'nil') continue;
    fillRect(
      ctx,
      stroke.box.x,
      stroke.box.y,
      stroke.box.width,
      stroke.box.height,
      pdfColor(stroke.edge.color)
    );
  }
}

/** Sheet offset that places a header or footer drawing where the editor places it. */
function storyDrawingOrigin(
  page: PageRecord,
  story: HeaderFooterStoryRecord,
  drawing: AnchoredDrawingRecord
): PdfOrigin {
  const placed = headerFooterAnchoredDrawingOrigin(drawing, story.box, page.box);
  return { x: placed.x - drawing.x - page.box.x, y: placed.y - drawing.y - page.box.y };
}

function paintStoryDrawings(
  ctx: PdfPaintContext,
  page: PageRecord,
  story: HeaderFooterStoryRecord,
  layer: 'behind' | 'inFront'
): void {
  for (const drawing of anchoredLayer(story.anchoredDrawings, layer))
    paintDrawing(ctx, drawing, storyDrawingOrigin(page, story, drawing));
}

function paintStory(ctx: PdfPaintContext, page: PageRecord, story: HeaderFooterStoryRecord): void {
  paintBlocks(ctx, story.fragments, {
    x: story.box.x - page.box.x,
    y: story.box.y - page.box.y,
  });
}

function paintNoteArea(
  ctx: PdfPaintContext,
  page: PageRecord,
  area: NoteAreaRecord | undefined
): void {
  if (!area) return;
  for (const furniture of [area.separator, area.continuationNotice]) {
    if (!furniture) continue;
    const x = furniture.box.x - page.box.x;
    const y = furniture.box.y - page.box.y;
    if (furniture.ruleStyle) {
      const color = pdfColor(furniture.ruleColor ?? null);
      const middle = y + furniture.box.height / 2;
      const right = x + furniture.box.width;
      if (furniture.ruleStyle === 'double') {
        strokeLine(ctx, [x, middle - 1], [right, middle - 1], 0.5, color);
        strokeLine(ctx, [x, middle + 1], [right, middle + 1], 0.5, color);
      } else {
        strokeLine(ctx, [x, middle], [right, middle], 0.5, color);
      }
    }
    paintBlocks(ctx, furniture.fragments, { x, y });
  }
  for (const note of area.notes)
    paintBlocks(ctx, note.fragments, { x: note.box.x - page.box.x, y: note.box.y - page.box.y });
}

/** Paint every layer of one page onto the current PDF page. */
export function paintPage(ctx: PdfPaintContext, page: PageRecord): void {
  const content: PdfOrigin = {
    x: page.contentBox.x - page.box.x,
    y: page.contentBox.y - page.box.y,
  };
  const stories = [page.header, page.footer].filter(
    (story): story is HeaderFooterStoryRecord => story !== undefined
  );

  paintPageBorders(ctx, page.pageBorders, 'back');
  for (const story of stories) paintStoryDrawings(ctx, page, story, 'behind');
  for (const story of stories) {
    paintStory(ctx, page, story);
    paintStoryDrawings(ctx, page, story, 'inFront');
  }
  for (const drawing of anchoredLayer(page.anchoredDrawings, 'behind'))
    paintDrawing(ctx, drawing, content);

  for (const separator of page.columnSeparators ?? []) {
    const x = content.x + separator.x + separator.width / 2;
    strokeLine(
      ctx,
      [x, content.y + separator.y],
      [x, content.y + separator.y + separator.height],
      Math.max(0.5, separator.width),
      '#000000'
    );
  }
  paintBlocks(ctx, page.fragments, content);
  paintNoteArea(ctx, page, page.footnotes);
  paintNoteArea(ctx, page, page.endnotes);

  for (const drawing of anchoredLayer(page.anchoredDrawings, 'inFront'))
    paintDrawing(ctx, drawing, content);
  paintPageBorders(ctx, page.pageBorders, 'front');
}
