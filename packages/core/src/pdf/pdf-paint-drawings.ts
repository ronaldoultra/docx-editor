// Pictures in the PDF: inline drawings, anchored drawings, and list picture bullets.
//
// Only bytes that the export session validated reach the PDF. A string is never passed to
// `doc.image`, because pdfkit reads a string as a file path.

import type { AnchoredDrawingRecord, InlineDrawingRecord } from '../layout/drawing-layout.ts';
import type { LayoutBox, ListMarkerPictureRecord } from '../layout/semantic-records.ts';
import { externalLinkTarget, type PdfOrigin, type PdfPaintContext } from './pdf-paint-context.ts';
import { paintTextbox } from './pdf-paint-textbox.ts';

type ImageFormat = 'png' | 'jpeg';

function sniffFormat(bytes: Uint8Array): ImageFormat | null {
  if (
    bytes.length > 8 &&
    bytes[0] === 0x89 &&
    bytes[1] === 0x50 &&
    bytes[2] === 0x4e &&
    bytes[3] === 0x47
  )
    return 'png';
  if (bytes.length > 3 && bytes[0] === 0xff && bytes[1] === 0xd8 && bytes[2] === 0xff)
    return 'jpeg';
  return null;
}

/** A copy that owns its whole buffer, so pdfkit never sees bytes outside the image. */
function ownedBuffer(bytes: Uint8Array): ArrayBuffer {
  return bytes.slice().buffer as ArrayBuffer;
}

function imageBytes(
  ctx: PdfPaintContext,
  source: InlineDrawingRecord | AnchoredDrawingRecord | ListMarkerPictureRecord
): ArrayBuffer | null {
  if (source.resource.kind !== 'ready') {
    if (source.resource.kind !== 'missing') ctx.warnings.add('image-not-loaded');
    return null;
  }
  const bytes = ctx.session.validatedImageBytes(source);
  if (!bytes) {
    ctx.warnings.add('image-not-loaded');
    return null;
  }
  if (!sniffFormat(bytes)) {
    ctx.warnings.add('image-format-not-supported');
    return null;
  }
  return ownedBuffer(bytes);
}

function finiteBox(box: LayoutBox): boolean {
  return (
    Number.isFinite(box.x) &&
    Number.isFinite(box.y) &&
    box.width > 0 &&
    box.height > 0 &&
    Number.isFinite(box.width) &&
    Number.isFinite(box.height)
  );
}

/** Draw one picture drawing with its crop, flips, and rotation. */
export function paintDrawing(
  ctx: PdfPaintContext,
  drawing: InlineDrawingRecord | AnchoredDrawingRecord,
  origin: PdfOrigin
): void {
  if (drawing.textboxStory) {
    paintTextbox(ctx, drawing, drawing.textboxStory, origin);
    return;
  }
  if (drawing.resource.kind === 'missing' && !drawing.vectorShape) return;
  const isPicture =
    drawing.resource.kind !== 'missing' &&
    drawing.vectorShape === null &&
    drawing.placeholderGraphicKind === null &&
    !drawing.textArt &&
    !drawing.groupPicture;
  if (!isPicture) {
    ctx.warnings.add('drawing-not-painted');
    return;
  }
  const buffer = imageBytes(ctx, drawing);
  if (!buffer) return;
  const extent: LayoutBox = {
    x: origin.x + drawing.x,
    y: origin.y + drawing.y,
    width: drawing.width,
    height: drawing.height,
  };
  if (!finiteBox(extent)) return;

  const crop = drawing.crop;
  const keptWidth = 1 - crop.left - crop.right;
  const keptHeight = 1 - crop.top - crop.bottom;
  if (!(keptWidth > 0.001) || !(keptHeight > 0.001)) return;
  const imageWidth = extent.width / keptWidth;
  const imageHeight = extent.height / keptHeight;

  const { rotationDegrees, flipHorizontal, flipVertical } = drawing.transform;
  const centerX = extent.x + extent.width / 2;
  const centerY = extent.y + extent.height / 2;
  const doc = ctx.doc.save();
  if (Number.isFinite(rotationDegrees) && rotationDegrees !== 0)
    doc.rotate(rotationDegrees, { origin: [centerX, centerY] });
  if (flipHorizontal || flipVertical) {
    doc.translate(centerX, centerY);
    doc.scale(flipHorizontal ? -1 : 1, flipVertical ? -1 : 1);
    doc.translate(-centerX, -centerY);
  }
  doc.rect(extent.x, extent.y, extent.width, extent.height).clip();
  try {
    doc.image(buffer, extent.x - crop.left * imageWidth, extent.y - crop.top * imageHeight, {
      width: imageWidth,
      height: imageHeight,
    });
  } catch {
    ctx.warnings.add('image-format-not-supported');
  }
  doc.restore();

  const href = externalLinkTarget(drawing.hyperlinkHref);
  if (href) ctx.doc.link(extent.x, extent.y, extent.width, extent.height, href);
}

/** Draw a list picture bullet. Returns false when the marker text must draw instead. */
export function paintMarkerPicture(
  ctx: PdfPaintContext,
  picture: ListMarkerPictureRecord,
  origin: PdfOrigin
): boolean {
  const buffer = imageBytes(ctx, picture);
  if (!buffer) return false;
  const box: LayoutBox = {
    x: origin.x + picture.box.x,
    y: origin.y + picture.box.y,
    width: picture.box.width,
    height: picture.box.height,
  };
  if (!finiteBox(box)) return false;
  try {
    ctx.doc.image(buffer, box.x, box.y, { width: box.width, height: box.height });
    return true;
  } catch {
    ctx.warnings.add('image-format-not-supported');
    return false;
  }
}

/** Anchored drawings of one z layer, in the order layout published them. */
export function anchoredLayer(
  drawings: readonly AnchoredDrawingRecord[] | undefined,
  layer: 'behind' | 'inFront'
): readonly AnchoredDrawingRecord[] {
  if (!drawings) return [];
  return drawings
    .filter((drawing) => drawing.behindDocument === (layer === 'behind'))
    .sort((a, b) => a.relativeHeight - b.relativeHeight);
}
