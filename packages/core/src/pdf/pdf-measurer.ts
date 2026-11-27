// A TextMeasurer over the faces that the PDF embeds, so layout and paint use one font.

import { glyphSizeFactorOf, type ResolvedRunStyle } from '../layout/run-style.ts';
import type { TextMeasurer } from '../layout/semantic-records.ts';
import type { PdfFontSet, ResolvedPdfFace } from './pdf-fonts.ts';

/** Small caps draw lowercase letters as capitals at this fraction of the size. */
export const SMALL_CAPS_SCALE = 0.8;

/** Face box ceiling in em, and gap ceiling in face boxes, as the shaped measurer bounds them. */
const MAX_FACE_BOX_EM = 4;
const MAX_LINE_GAP_FACE_BOXES = 0.5;

/** Bound on cached widths per face and size. A file controls which strings are asked. */
const MAX_CACHED_WIDTHS = 4096;

/** One piece of a run after caps: text drawn at a size factor. */
export interface CasePiece {
  readonly text: string;
  readonly sizeFactor: number;
}

/** Apply `w:caps` and `w:smallCaps`. Small caps split lowercase runs into smaller capitals. */
export function casePieces(text: string, style: ResolvedRunStyle): readonly CasePiece[] {
  if (style.caps) return [{ text: text.toUpperCase(), sizeFactor: 1 }];
  if (!style.smallCaps) return [{ text, sizeFactor: 1 }];
  const pieces: CasePiece[] = [];
  let current = '';
  let currentLower = false;
  for (const char of text) {
    const lower = char !== char.toUpperCase();
    if (current !== '' && lower !== currentLower) {
      pieces.push(
        currentLower
          ? { text: current.toUpperCase(), sizeFactor: SMALL_CAPS_SCALE }
          : { text: current, sizeFactor: 1 }
      );
      current = '';
    }
    current += char;
    currentLower = lower;
  }
  if (current !== '')
    pieces.push(
      currentLower
        ? { text: current.toUpperCase(), sizeFactor: SMALL_CAPS_SCALE }
        : { text: current, sizeFactor: 1 }
    );
  return pieces;
}

/** Characters that Word draws as another glyph when the face lacks their own. */
const GLYPH_SUBSTITUTES: ReadonlyMap<number, string> = new Map([
  [0x2011, '-'], // non-breaking hyphen (`w:noBreakHyphen`)
  [0x2010, '-'], // hyphen
  [0x00a0, ' '], // no-break space
  [0x202f, ' '], // narrow no-break space
  [0x2007, ' '], // figure space
]);

/**
 * Control and format characters that Word does not draw: page and column breaks (U+000C),
 * the object placeholder (U+FFFC), zero-width marks, and the byte order mark. A face draws
 * them as a box or, in a standard PDF font, as an unrelated letter.
 */
function isInvisible(codePoint: number): boolean {
  return (
    codePoint < 0x20 ||
    (codePoint >= 0x7f && codePoint < 0xa0) ||
    (codePoint >= 0x200b && codePoint <= 0x200f) ||
    (codePoint >= 0x2060 && codePoint <= 0x2064) ||
    codePoint === 0xfeff ||
    codePoint === 0xfffc
  );
}

/**
 * The text to shape and draw in `face`. The measurer and the painter both call this, so
 * a substitute never makes paint wider or narrower than layout measured.
 */
export function drawableText(face: ResolvedPdfFace, text: string): string {
  let result = '';
  let changed = false;
  for (const char of text) {
    const codePoint = char.codePointAt(0)!;
    if (isInvisible(codePoint)) {
      changed = true;
      continue;
    }
    const substitute = GLYPH_SUBSTITUTES.get(codePoint);
    if (substitute !== undefined && !face.face.font.hasGlyphForCodePoint(codePoint)) {
      result += substitute;
      changed = true;
    } else {
      result += char;
    }
  }
  return changed ? result : text;
}

/** Natural advance of `text` in `face` at `sizePt`, before scaling and spacing. */
export function faceAdvance(face: ResolvedPdfFace, text: string, sizePt: number): number {
  if (text === '') return 0;
  const font = face.face.font;
  try {
    return (font.layout(text).advanceWidth / font.unitsPerEm) * sizePt;
  } catch {
    return text.length * sizePt * 0.5;
  }
}

/** Word's single line box for a face: ascent + descent + line gap, gap above the baseline. */
export function faceLineBox(
  face: ResolvedPdfFace,
  sizePt: number
): { height: number; baseline: number } {
  if (face.lineBox)
    return { height: face.lineBox.heightEm * sizePt, baseline: face.lineBox.baselineEm * sizePt };
  const font = face.face.font;
  const upem = font.unitsPerEm;
  const ascent = Math.max(0, font.ascent) / upem;
  const descent = Math.abs(Math.min(0, font.descent)) / upem;
  const rawBox = ascent + descent;
  if (!(rawBox > 0)) return { height: sizePt * 1.2, baseline: sizePt * 0.9 };
  const squeeze = rawBox > MAX_FACE_BOX_EM ? MAX_FACE_BOX_EM / rawBox : 1;
  const faceBox = rawBox * squeeze;
  const gap = Math.min(Math.max(0, font.lineGap / upem), faceBox * MAX_LINE_GAP_FACE_BOXES);
  return { height: (faceBox + gap) * sizePt, baseline: (ascent * squeeze + gap) * sizePt };
}

/** Resolve the face that draws a run of `style`. */
export function faceForStyle(fonts: PdfFontSet, style: ResolvedRunStyle): ResolvedPdfFace | null {
  return fonts.resolve(style.fontFamily, style.bold, style.italic);
}

/**
 * Measure text with the export's faces. Advance, then horizontal scale, then character
 * spacing: the order Word applies, and the order the fixed measurer uses.
 */
export function createPdfMeasurer(fonts: PdfFontSet, fallback: TextMeasurer): TextMeasurer {
  const widths = new Map<string, Map<string, number>>();
  const cachedAdvance = (face: ResolvedPdfFace, text: string, sizePt: number): number => {
    const bucketKey = `${face.face.key}|${sizePt}`;
    let bucket = widths.get(bucketKey);
    if (!bucket) {
      bucket = new Map();
      widths.set(bucketKey, bucket);
    }
    const cached = bucket.get(text);
    if (cached !== undefined) return cached;
    const width = faceAdvance(face, text, sizePt);
    if (bucket.size >= MAX_CACHED_WIDTHS) bucket.clear();
    bucket.set(text, width);
    return width;
  };

  return {
    measure(text, style) {
      const face = faceForStyle(fonts, style);
      if (!face) return fallback.measure(text, style);
      const sizePt = style.fontSizePt * glyphSizeFactorOf(style);
      let advance = 0;
      for (const piece of casePieces(drawableText(face, text), style))
        advance += cachedAdvance(face, piece.text, sizePt * piece.sizeFactor);
      return (
        advance * (style.horizontalScalePercent / 100) + text.length * style.characterSpacingPt
      );
    },
    lineMetrics(style) {
      const face = faceForStyle(fonts, style);
      if (!face) return fallback.lineMetrics(style);
      return faceLineBox(face, style.fontSizePt * glyphSizeFactorOf(style));
    },
    hasResolvedFont(style) {
      return faceForStyle(fonts, style) !== null;
    },
    faceCovers(text, style) {
      const face = faceForStyle(fonts, style);
      if (!face) return undefined;
      for (const char of text) {
        const codePoint = char.codePointAt(0)!;
        if (codePoint < 0x20) continue;
        if (!face.face.font.hasGlyphForCodePoint(codePoint)) return false;
      }
      return true;
    },
    syntheticBold(style) {
      return faceForStyle(fonts, style)?.syntheticBold === true;
    },
  };
}
