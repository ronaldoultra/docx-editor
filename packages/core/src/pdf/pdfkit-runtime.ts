/// <reference path="./pdfkit-standalone.d.ts" />
// The PDF writer, and the face parser that reads fonts through the same document.
//
// The self-contained pdfkit build runs in browsers and in Node.js alike, so one export path
// serves both. The core build inlines it into the lazy `pdf` chunk: the editor loads it the
// first time the user exports, never with the editor itself.

import PDFDocument from 'pdfkit/js/pdfkit.standalone.js';
import type { PdfFaceParser, PdfParsedFont } from './pdf-fonts.ts';

export { PDFDocument };

function isParsedFont(value: unknown): value is PdfParsedFont {
  if (!value || typeof value !== 'object') return false;
  const font = value as Partial<PdfParsedFont>;
  return (
    typeof font.unitsPerEm === 'number' &&
    font.unitsPerEm > 0 &&
    typeof font.layout === 'function' &&
    typeof font.hasGlyphForCodePoint === 'function'
  );
}

/**
 * Register each face with `doc` and read back pdfkit's parsed font. pdfkit embeds a face only
 * when text uses it, so a face that layout asked for but the PDF never draws adds no bytes.
 */
export function pdfkitFaceParser(doc: PDFKit.PDFDocument): PdfFaceParser {
  return (key, bytes) => {
    try {
      doc.registerFont(key, bytes as unknown as ArrayBuffer);
      doc.font(key);
      // pdfkit keeps the parsed fontkit font on its current font. It has no public getter.
      const font = (doc as unknown as { readonly _font?: { readonly font?: unknown } })._font?.font;
      return isParsedFont(font) ? font : null;
    } catch {
      return null;
    }
  };
}

/** WinAnsi characters above U+00FF that the standard PDF fonts draw (ISO 32000-1, D.2). */
const WIN_ANSI_EXTRA = new Set([
  0x0152, 0x0153, 0x0160, 0x0161, 0x0178, 0x017d, 0x017e, 0x0192, 0x02c6, 0x02dc, 0x2013, 0x2014,
  0x2018, 0x2019, 0x201a, 0x201c, 0x201d, 0x201e, 0x2020, 0x2021, 0x2022, 0x2026, 0x2030, 0x2039,
  0x203a, 0x20ac, 0x2122,
]);

/** One of the standard PDF fonts that the fallback uses, with Word's line box for its family. */
export type PdfStandardFontName =
  | 'Helvetica'
  | 'Helvetica-Bold'
  | 'Helvetica-Oblique'
  | 'Helvetica-BoldOblique'
  | 'Times-Roman'
  | 'Times-Bold'
  | 'Times-Italic'
  | 'Times-BoldItalic'
  | 'Courier'
  | 'Courier-Bold'
  | 'Courier-Oblique'
  | 'Courier-BoldOblique';

/**
 * Vertical metrics per 1000 units of the families the standard fonts stand in for: Arial,
 * Times New Roman, and Courier New (`hhea`, scaled from 2048 units). The AFM values describe
 * the glyphs, not Word's line box, and would make every line about 20% short.
 */
const STANDARD_LINE_METRICS = {
  Helvetica: { ascent: 905, descent: -212, lineGap: 33 },
  Times: { ascent: 891, descent: -216, lineGap: 42 },
  Courier: { ascent: 833, descent: -300, lineGap: 0 },
} as const;

/**
 * Read a standard PDF font through `doc`. pdfkit carries their metrics, so this fallback
 * needs no file and no network. It draws only WinAnsi characters.
 */
export function pdfkitStandardFont(
  doc: PDFKit.PDFDocument,
  name: PdfStandardFontName
): PdfParsedFont | null {
  try {
    doc.font(name);
    const standard = (
      doc as unknown as {
        readonly _font?: { widthOfString?(text: string, size: number): number };
      }
    )._font;
    if (!standard || typeof standard.widthOfString !== 'function') return null;
    const widthOf = standard.widthOfString.bind(standard);
    const metrics = STANDARD_LINE_METRICS[name.split('-')[0] as keyof typeof STANDARD_LINE_METRICS];
    return {
      unitsPerEm: 1000,
      ...metrics,
      hasGlyphForCodePoint: (codePoint) =>
        (codePoint >= 0x20 && codePoint <= 0x7e) ||
        (codePoint >= 0xa0 && codePoint <= 0xff) ||
        WIN_ANSI_EXTRA.has(codePoint),
      layout: (text) => ({ advanceWidth: widthOf(text, 1000) }),
    };
  } catch {
    return null;
  }
}
