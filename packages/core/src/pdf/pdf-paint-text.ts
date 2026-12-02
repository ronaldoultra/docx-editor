// Text in the PDF: one call per span, at the position layout published.
//
// Layout already decided every break and every x. Paint only fits each span into its box:
// justified lines spread the gap over their spaces, and other lines absorb a small
// difference in character spacing.

import {
  baselineShiftPtOf,
  glyphSizeFactorOf,
  type ResolvedRunStyle,
} from '../layout/run-style.ts';
import { styleForFontSlot } from '../layout/script-itemization.ts';
import type { LineRecord, ListMarkerRecord, StyleSpanRecord } from '../layout/semantic-records.ts';
import type { ResolvedPdfFace } from './pdf-fonts.ts';
import { casePieces, drawableText, faceAdvance, faceForStyle } from './pdf-measurer.ts';
import { paintDrawing, paintMarkerPicture } from './pdf-paint-drawings.ts';
import {
  externalLinkTarget,
  fillRect,
  highlightColor,
  pdfColor,
  revisionColor,
  strokeLine,
  useFace,
  type PdfOrigin,
  type PdfPaintContext,
} from './pdf-paint-context.ts';

/** Slant of a synthesized italic, as Word and most renderers draw it. */
const SYNTHETIC_ITALIC_SKEW = 0.2;
/** Stroke width of a synthesized bold, in em. */
const SYNTHETIC_BOLD_STROKE_EM = 0.03;
/** A span is fitted by character spacing only while the change stays this small, in em. */
const MAX_SPACING_FIT_EM = 0.25;

const LEADER_GLYPH: Readonly<Record<string, string>> = {
  dot: '.',
  hyphen: '-',
  underscore: '_',
  heavy: '_',
  middleDot: '·',
};

interface TextRun {
  readonly text: string;
  readonly sizePt: number;
}

interface SpanInk {
  readonly color: string;
  readonly underline: { readonly color: string; readonly variant: string } | null;
  readonly strike: 'single' | 'double' | null;
}

function spanInk(ctx: PdfPaintContext, span: StyleSpanRecord, style: ResolvedRunStyle): SpanInk {
  const base = pdfColor(style.color);
  const revision = ctx.showRevisions
    ? [...(span.revisions ?? [])].reverse().find((entry) => entry.kind !== 'format')
    : undefined;
  if (revision) {
    const color = revisionColor(ctx, revision);
    const removed = revision.kind === 'delete' || revision.kind === 'moveFrom';
    return {
      color,
      underline: removed
        ? null
        : { color, variant: revision.kind === 'moveTo' ? 'double' : 'single' },
      strike: removed ? (revision.kind === 'moveFrom' ? 'double' : 'single') : null,
    };
  }
  const underline =
    style.underline && style.underline.variant !== 'none'
      ? { color: pdfColor(style.underline.color, base), variant: style.underline.variant }
      : null;
  return {
    color: base,
    underline,
    strike: style.doubleStrike ? 'double' : style.strike ? 'single' : null,
  };
}

/** Text that the span draws, after line-end and soft-hyphen rules. */
function drawnText(span: StyleSpanRecord): string {
  if (span.optionalHyphenBreak) return '-';
  return span.text.replace(/[\t\n\r­]/g, '');
}

function drawRun(
  ctx: PdfPaintContext,
  face: ResolvedPdfFace,
  run: TextRun,
  x: number,
  baselineY: number,
  color: string,
  characterSpacing: number,
  horizontalScale: number
): void {
  if (run.text === '') return;
  useFace(ctx, face, run.sizePt);
  const doc = ctx.doc;
  const synthetic = face.syntheticBold || face.syntheticItalic;
  if (synthetic) doc.save();
  if (face.syntheticItalic)
    doc.transform(1, 0, -SYNTHETIC_ITALIC_SKEW, 1, SYNTHETIC_ITALIC_SKEW * baselineY, 0);
  if (face.syntheticBold) doc.lineWidth(run.sizePt * SYNTHETIC_BOLD_STROKE_EM).strokeColor(color);
  // `horizontalScaling` is a pdfkit 0.17 option that @types/pdfkit does not declare yet.
  const options: PDFKit.Mixins.TextOptions & { readonly horizontalScaling: number } = {
    lineBreak: false,
    baseline: 'alphabetic',
    // pdfkit multiplies character spacing by the horizontal scale. Word does not.
    characterSpacing: (characterSpacing * 100) / horizontalScale,
    horizontalScaling: horizontalScale,
    ...(face.syntheticBold ? { fill: true, stroke: true } : {}),
  };
  doc.fillColor(color).text(run.text, x, baselineY, options);
  if (synthetic) doc.restore();
}

/** Natural width of runs with the run style's spacing and scale. */
function naturalWidth(
  face: ResolvedPdfFace,
  runs: readonly TextRun[],
  characterSpacing: number,
  horizontalScale: number
): number {
  let width = 0;
  for (const run of runs) {
    width += faceAdvance(face, run.text, run.sizePt) * (horizontalScale / 100);
    width += run.text.length * characterSpacing;
  }
  return width;
}

function paintRuns(
  ctx: PdfPaintContext,
  face: ResolvedPdfFace,
  runs: readonly TextRun[],
  x: number,
  baselineY: number,
  color: string,
  style: ResolvedRunStyle,
  target: number,
  justify: boolean,
  fit: boolean
): void {
  const scale = style.horizontalScalePercent > 0 ? style.horizontalScalePercent : 100;
  let spacing = style.characterSpacingPt;
  let hScale = scale;
  const natural = naturalWidth(face, runs, spacing, hScale);
  const text = runs.map((run) => run.text).join('');
  const spaces = text.split(' ').length - 1;

  if (fit && justify && spaces > 0 && target > natural + 0.01) {
    // Spread the justification gap over the spaces, word by word.
    const extra = (target - natural) / spaces;
    let cursor = x;
    for (const run of runs) {
      const words = run.text.split(' ');
      words.forEach((word, index) => {
        const piece = index < words.length - 1 ? `${word} ` : word;
        drawRun(
          ctx,
          face,
          { text: piece, sizePt: run.sizePt },
          cursor,
          baselineY,
          color,
          spacing,
          hScale
        );
        cursor += faceAdvance(face, piece, run.sizePt) * (hScale / 100) + piece.length * spacing;
        if (index < words.length - 1) cursor += extra;
      });
    }
    return;
  }

  if (fit && natural > 0 && Math.abs(target - natural) > 0.01) {
    const count = Math.max(1, text.length);
    const perChar = (target - natural) / count;
    const sizePt = runs[0]?.sizePt ?? style.fontSizePt;
    if (Math.abs(perChar) <= sizePt * MAX_SPACING_FIT_EM) spacing += perChar;
    else hScale = Math.max(1, (hScale * target) / natural);
  }
  let cursor = x;
  for (const run of runs) {
    drawRun(ctx, face, run, cursor, baselineY, color, spacing, hScale);
    cursor += faceAdvance(face, run.text, run.sizePt) * (hScale / 100) + run.text.length * spacing;
  }
}

function paintLeader(
  ctx: PdfPaintContext,
  span: StyleSpanRecord,
  face: ResolvedPdfFace,
  sizePt: number,
  x: number,
  baselineY: number,
  color: string
): void {
  const glyph = span.tabLeader ? LEADER_GLYPH[span.tabLeader] : undefined;
  if (!glyph) return;
  const natural = faceAdvance(face, glyph, sizePt);
  const step =
    span.tabLeaderAdvancePt && span.tabLeaderAdvancePt > 0 ? span.tabLeaderAdvancePt : natural;
  if (!(step > 0)) return;
  const count = Math.min(4096, Math.floor(span.box.width / step));
  if (count <= 0) return;
  drawRun(
    ctx,
    face,
    { text: glyph.repeat(count), sizePt },
    x,
    baselineY,
    color,
    step - natural,
    100
  );
}

function paintDecorations(
  ctx: PdfPaintContext,
  ink: SpanInk,
  x: number,
  width: number,
  baselineY: number,
  sizePt: number
): void {
  const thickness = Math.max(0.4, sizePt * 0.05);
  if (ink.underline) {
    const y = baselineY + sizePt * 0.12;
    const variant = ink.underline.variant;
    const dash = /dot/i.test(variant)
      ? [thickness, thickness * 2]
      : /dash/i.test(variant)
        ? [thickness * 4, thickness * 2]
        : undefined;
    const weight = /thick|heavy/i.test(variant) ? thickness * 2 : thickness;
    strokeLine(ctx, [x, y], [x + width, y], weight, ink.underline.color, dash);
    if (/double/i.test(variant))
      strokeLine(
        ctx,
        [x, y + thickness * 2],
        [x + width, y + thickness * 2],
        weight,
        ink.underline.color
      );
  }
  if (ink.strike) {
    const y = baselineY - sizePt * 0.28;
    if (ink.strike === 'double') {
      strokeLine(ctx, [x, y - thickness], [x + width, y - thickness], thickness, ink.color);
      strokeLine(ctx, [x, y + thickness], [x + width, y + thickness], thickness, ink.color);
    } else {
      strokeLine(ctx, [x, y], [x + width, y], thickness, ink.color);
    }
  }
}

function paintSpan(
  ctx: PdfPaintContext,
  line: LineRecord,
  span: StyleSpanRecord,
  origin: PdfOrigin,
  justify: boolean
): void {
  if (span.unsupported || span.noteSeparator) return;
  if (span.equation) {
    ctx.warnings.add('equation-not-painted');
    return;
  }
  const style = styleForFontSlot(span.style, span.fontSlot);
  if (style.hidden) return;
  const face = faceForStyle(ctx.fonts, style);
  if (!face) {
    ctx.warnings.add('font-not-resolved');
    return;
  }
  if (face.substitutedFor !== undefined && span.text.trim() !== '')
    ctx.warnings.substituted(face.substitutedFor);
  const sizePt = style.fontSizePt * glyphSizeFactorOf(style);
  const boxX = origin.x + span.box.x;
  const lineTop = origin.y + line.box.y;
  const baselineY = lineTop + line.baseline - baselineShiftPtOf(style);

  const background =
    highlightColor(style.highlight) ?? (style.shading ? pdfColor(style.shading) : null);
  if (background)
    fillRect(
      ctx,
      boxX,
      lineTop,
      span.box.width,
      Math.min(span.box.height + line.leading, line.box.height),
      background
    );

  const ink = spanInk(ctx, span, style);
  const inkX = boxX + (span.glyphOffsetPt ?? 0);
  if (span.text.includes('\t') && span.tabLeader) {
    paintLeader(ctx, span, face, sizePt, inkX, baselineY, ink.color);
  } else {
    const text = drawableText(face, drawnText(span));
    if (text !== '') {
      const runs = casePieces(text, style).map((piece) => ({
        text: piece.text,
        sizePt: sizePt * piece.sizeFactor,
      }));
      const fit = !span.lineEndWhitespace && !span.projected;
      paintRuns(ctx, face, runs, inkX, baselineY, ink.color, style, span.box.width, justify, fit);
    }
  }
  paintDecorations(ctx, ink, boxX, span.box.width, baselineY, sizePt);

  const linkTop = lineTop;
  const linkHeight = line.box.height;
  const external = externalLinkTarget(span.link?.href);
  if (external) ctx.doc.link(boxX, linkTop, span.box.width, linkHeight, external);
  else if (span.link?.anchor && ctx.destinations.has(span.link.anchor))
    ctx.doc.goTo(boxX, linkTop, span.box.width, linkHeight, span.link.anchor);
}

/** Paint one line: its spans, then its inline drawings. */
export function paintLine(
  ctx: PdfPaintContext,
  line: LineRecord,
  origin: PdfOrigin,
  justify: boolean
): void {
  for (const span of line.spans) paintSpan(ctx, line, span, origin, justify);
  for (const drawing of line.drawings ?? []) paintDrawing(ctx, drawing, origin);
}

/** Paint a list marker on the first line's baseline. */
export function paintListMarker(
  ctx: PdfPaintContext,
  marker: ListMarkerRecord,
  firstLine: LineRecord | undefined,
  origin: PdfOrigin
): void {
  if (marker.picture && paintMarkerPicture(ctx, marker.picture, origin)) return;
  const baselineTop = firstLine
    ? firstLine.box.y + firstLine.baseline
    : marker.box.y + marker.box.height * 0.8;
  for (const piece of marker.pieces ?? [marker]) {
    if (piece.style.hidden || piece.text === '') continue;
    const face = faceForStyle(ctx.fonts, piece.style);
    if (!face) {
      ctx.warnings.add('font-not-resolved');
      continue;
    }
    if (face.substitutedFor !== undefined) ctx.warnings.substituted(face.substitutedFor);
    const sizePt = piece.style.fontSizePt * glyphSizeFactorOf(piece.style);
    const runs = casePieces(drawableText(face, piece.text.replace(/\t/g, '')), piece.style).map(
      (part) => ({
        text: part.text,
        sizePt: sizePt * part.sizeFactor,
      })
    );
    paintRuns(
      ctx,
      face,
      runs,
      origin.x + piece.box.x,
      origin.y + baselineTop - baselineShiftPtOf(piece.style),
      pdfColor(piece.style.color),
      piece.style,
      piece.box.width,
      false,
      false
    );
  }
}
