// Shared state and small helpers for the PDF painters.

import type { ExportSession } from '../export/export-session.ts';
import type { RevisionAttribution } from '../layout/revision-projection.ts';
import type { PdfFontSet, ResolvedPdfFace } from './pdf-fonts.ts';

/** Something the PDF could not draw as the editor draws it. @public */
export interface PdfExportWarning {
  readonly code:
    | 'drawing-not-painted'
    | 'image-format-not-supported'
    | 'image-not-loaded'
    | 'equation-not-painted'
    | 'font-not-resolved'
    | 'font-substituted'
    | 'standard-font-fallback';
  /**
   * How many times the export met this case. For `font-substituted`, the number of families
   * in `families`.
   */
  readonly count: number;
  /**
   * For `font-substituted`: the families that the document names and that no face covers,
   * as the document writes them. A substitute face draws them. The names come from the file.
   */
  readonly families?: readonly string[];
}

/** Substituted family names that one export reports at most. The names come from the file. */
export const MAX_SUBSTITUTED_FAMILIES = 32;
/** Characters of one reported family name at most. A longer name is cut. */
export const MAX_FAMILY_NAME_LENGTH = 64;

/** Counts warnings by code, so a large document reports each case once. */
export class PdfWarningCollector {
  readonly #counts = new Map<PdfExportWarning['code'], number>();
  /** Substituted families by folded name, with the name as the document first wrote it. */
  readonly #families = new Map<string, string>();

  add(code: PdfExportWarning['code']): void {
    this.#counts.set(code, (this.#counts.get(code) ?? 0) + 1);
  }

  /**
   * Note that a substitute face drew text of `family`. The warning lists each family once, at
   * most {@link MAX_SUBSTITUTED_FAMILIES} of them, each cut to
   * {@link MAX_FAMILY_NAME_LENGTH} characters.
   */
  substituted(family: string): void {
    const name = family.trim().slice(0, MAX_FAMILY_NAME_LENGTH);
    const key = name.toLowerCase();
    if (key === '' || this.#families.has(key)) return;
    if (this.#families.size >= MAX_SUBSTITUTED_FAMILIES) return;
    this.#families.set(key, name);
    this.#counts.set('font-substituted', this.#families.size);
  }

  list(): readonly PdfExportWarning[] {
    return Object.freeze(
      [...this.#counts].map(([code, count]) =>
        Object.freeze(
          code === 'font-substituted'
            ? { code, count, families: Object.freeze([...this.#families.values()]) }
            : { code, count }
        )
      )
    );
  }
}

/** Offset, in points, from a record's coordinate space to the sheet's top-left corner. */
export interface PdfOrigin {
  readonly x: number;
  readonly y: number;
}

/** Everything one export's painters share. */
export interface PdfPaintContext {
  readonly doc: PDFKit.PDFDocument;
  readonly fonts: PdfFontSet;
  readonly session: ExportSession;
  readonly warnings: PdfWarningCollector;
  /** Bookmark names that have a named destination in this PDF. */
  readonly destinations: ReadonlySet<string>;
  /** Stable author color slots from the editor session. */
  readonly authorSlots: Readonly<Record<string, number>>;
  /** Draw revision markup: only `all-markup` lays out both sides of a change. */
  readonly showRevisions: boolean;
}

const HEX = /^[0-9A-Fa-f]{6}$/;

/** `#RRGGBB` for a validated hex color, or the fallback. */
export function pdfColor(value: string | null | undefined, fallback = '#000000'): string {
  return typeof value === 'string' && HEX.test(value) ? `#${value}` : fallback;
}

/** `ST_HighlightColor` names (ECMA-376 §17.18.40). */
const HIGHLIGHT_COLORS: ReadonlyMap<string, string> = new Map([
  ['black', '#000000'],
  ['blue', '#0000FF'],
  ['cyan', '#00FFFF'],
  ['green', '#00FF00'],
  ['magenta', '#FF00FF'],
  ['red', '#FF0000'],
  ['yellow', '#FFFF00'],
  ['white', '#FFFFFF'],
  ['darkBlue', '#000080'],
  ['darkCyan', '#008080'],
  ['darkGreen', '#008000'],
  ['darkMagenta', '#800080'],
  ['darkRed', '#800000'],
  ['darkYellow', '#808000'],
  ['darkGray', '#808080'],
  ['lightGray', '#C0C0C0'],
]);

export function highlightColor(name: string | null): string | null {
  return name === null ? null : (HIGHLIGHT_COLORS.get(name) ?? null);
}

/** Author colors for revision markup, by session slot. */
const AUTHOR_COLORS = [
  '#B5082E',
  '#2E74B5',
  '#548235',
  '#7030A0',
  '#C55A11',
  '#1F6E6E',
  '#8B6914',
  '#C00080',
] as const;

export function revisionColor(ctx: PdfPaintContext, revision: RevisionAttribution): string {
  const slot = Object.hasOwn(ctx.authorSlots, revision.author)
    ? ctx.authorSlots[revision.author]!
    : 0;
  return AUTHOR_COLORS[slot % AUTHOR_COLORS.length]!;
}

/** Select a face and size. The font set registered the face when it parsed it. */
export function useFace(ctx: PdfPaintContext, face: ResolvedPdfFace, sizePt: number): void {
  ctx.doc.font(face.face.key).fontSize(sizePt);
}

const LINK_SCHEME = /^(?:https?|mailto|tel|ftp):/i;

/**
 * Link targets are already sanitized at the trust boundary. This second check keeps the PDF
 * sink on the same allowlist, so a future record change cannot widen it.
 */
export function externalLinkTarget(href: string | null | undefined): string | null {
  if (typeof href !== 'string' || href.length === 0 || href.length > 2048) return null;
  if (/[\t\n\r]/.test(href)) return null;
  return LINK_SCHEME.test(href) ? href : null;
}

/** Fill one rectangle with a color. Zero or negative sizes draw nothing. */
export function fillRect(
  ctx: PdfPaintContext,
  x: number,
  y: number,
  width: number,
  height: number,
  color: string
): void {
  if (!(width > 0) || !(height > 0)) return;
  ctx.doc.save().rect(x, y, width, height).fill(color).restore();
}

/** Stroke one straight line. */
export function strokeLine(
  ctx: PdfPaintContext,
  from: readonly [number, number],
  to: readonly [number, number],
  width: number,
  color: string,
  dash?: readonly number[]
): void {
  if (!(width > 0)) return;
  const doc = ctx.doc.save().lineWidth(width).strokeColor(color);
  if (dash && dash.length > 0) doc.dash(dash[0]!, { space: dash[1] ?? dash[0]! });
  doc.moveTo(from[0], from[1]).lineTo(to[0], to[1]).stroke().restore();
}
