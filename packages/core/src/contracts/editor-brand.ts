// The client brand contract of the `applyBrand` command. Split from `editor.ts`, which
// re-exports it.

import type { FontSource } from './editor-fonts.ts';

/**
 * A client brand standard: the visual identity that `applyBrand` writes into a document.
 *
 * The host defines the brands. `applyBrand` writes the colors and fonts into the theme and the
 * `Title`, `Heading1` to `Heading3`, and `Hyperlink` styles, and the header and footer into one
 * block content control with the tag `docx-brand:<id>` in the `default` header and footer of
 * each section. A later brand replaces only that content control. `applyBrand` refuses a value
 * that is not valid with `invalidArgs` and a reason that names the field, and writes nothing.
 *
 * @example
 * ```ts
 * editor.exec({
 *   type: 'applyBrand',
 *   brand: {
 *     id: 'aurora',
 *     name: 'Clínica Aurora',
 *     colors: { primary: '1F3A5F', hyperlink: '0563C1' },
 *     fonts: { headings: 'Cambria', body: 'Arial' },
 *     logo: { data: pngBytes, widthPt: 120, heightPt: 40, placement: 'header-right' },
 *     header: { lines: ['Clínica Aurora', 'Rua das Flores, 100'], rule: true },
 *     footer: { lines: ['Paciente: {{ paciente }}'], pageNumber: 'page-of-pages' },
 *   },
 * });
 * ```
 *
 * @public
 */
export interface DocxBrand {
  /** The brand id, `^[a-z0-9-]{1,64}$`. It goes into the content control tag `docx-brand:<id>`. */
  readonly id: string;
  /** The name a picker shows. It goes into the content control alias. */
  readonly name: string;
  readonly colors: DocxBrandColors;
  readonly fonts: DocxBrandFonts;
  /** The logo in the header. Omitted: the header has no picture. */
  readonly logo?: DocxBrandLogo;
  /** The brand content of the `default` header. Omitted: the brand writes no header content. */
  readonly header?: DocxBrandFurniture;
  /** The brand content of the `default` footer. Omitted: the brand writes no footer content. */
  readonly footer?: DocxBrandFurniture;
  /**
   * Lock the brand content controls against edits and deletion (`sdtContentLocked`).
   * Defaults to true.
   */
  readonly locked?: boolean;
}

/**
 * The brand colors, each as six hexadecimal digits `RRGGBB` without `#`.
 *
 * They go into the theme color scheme: `primary` is `accent1`, `secondary` is `accent2`,
 * `accents` are `accent3` to `accent6`, `text` is `dk1`, and `hyperlink` is `hlink`. An omitted
 * color keeps the theme value. `primary` also colors the headings.
 *
 * @public
 */
export interface DocxBrandColors {
  readonly primary: string;
  readonly secondary?: string;
  /** Up to four more accent colors, for `accent3` to `accent6` in order. */
  readonly accents?: readonly string[];
  readonly text?: string;
  readonly hyperlink?: string;
}

/**
 * The brand fonts. Each name has 1 to 31 characters, with no control characters and no `;`, `{`,
 * `}`, or `<`.
 *
 * `headings` goes into the theme major font and the heading styles. `body` goes into the theme
 * minor font and the default run fonts.
 *
 * @public
 */
export interface DocxBrandFonts {
  readonly headings: string;
  readonly body: string;
  /**
   * Font bytes for the brand families. An adapter merges them into its font configuration before
   * the engine starts. `applyBrand` does not read them.
   */
  readonly sources?: readonly FontSource[];
}

/** Where the brand logo shows in the header. */
export type DocxBrandLogoPlacement = 'header-left' | 'header-center' | 'header-right';

/**
 * The brand logo, written as one media part and an inline picture in each header.
 *
 * @public
 */
export interface DocxBrandLogo {
  /** PNG or JPEG bytes, at most 2 MB. The magic bytes set the type. */
  readonly data: Uint8Array;
  /** The width in points. Finite and positive. Clamped to the page content width. */
  readonly widthPt: number;
  /** The height in points. Finite and positive. Clamped to 200 pt. The aspect ratio stays. */
  readonly heightPt: number;
  /** Defaults to `header-left`. */
  readonly placement?: DocxBrandLogoPlacement;
  /** The alternative text of the picture. Defaults to the brand name. */
  readonly altText?: string;
}

/** The page number fields in the brand footer or header. */
export type DocxBrandPageNumber = 'none' | 'page' | 'page-of-pages';

/**
 * The brand content of a header or a footer.
 *
 * @public
 */
export interface DocxBrandFurniture {
  /** At most 8 lines of 500 characters. Control characters are removed. */
  readonly lines?: readonly string[];
  /** Defaults to `left`. */
  readonly align?: 'left' | 'center' | 'right';
  /** The text color, `RRGGBB`. Defaults to the brand `text` color. */
  readonly color?: string;
  /** A rule under the header content, or over the footer content. Defaults to false. */
  readonly rule?: boolean;
  /** `page` writes the `PAGE` field; `page-of-pages` writes `PAGE` and `NUMPAGES`. Defaults to `none`. */
  readonly pageNumber?: DocxBrandPageNumber;
}

/**
 * When an adapter applies the active brand to a document that opens: `'blank'` only to a
 * document with no brand content control, `'open'` to every document, `'manual'` never.
 *
 * @public
 */
export type DocxBrandApplyPolicy = 'blank' | 'open' | 'manual';

/**
 * The result of `brandDocumentBytes`: the bytes to open, and whether the brand was written, or
 * a refusal.
 *
 * @public
 */
export type DocxBrandBytesResult =
  | { readonly ok: true; readonly bytes: Uint8Array; readonly applied: boolean }
  | {
      readonly ok: false;
      readonly code: 'invalidArgs' | 'unsupported';
      readonly reason: string;
    };
