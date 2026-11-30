// Client brand checks: every value of a host brand standard, checked and clamped before the
// brand package write touches a part.
//
// The brand comes from the host, but its logo bytes, font names and text go into the package
// and the paint path like file data, so they pass the same checks. The input is `unknown`:
// the store lane does not import the public contract, and a host value can be any shape at
// run time. The output is the normalized write the package lane reads, with every default set.
//
// A refusal names the field (`colors.primary`, `header.lines[2]`) in `reason`, so the command
// can return `invalidArgs` with it and write nothing.
import { validateEmbeddedImageBytes } from './drawing-package-edit.ts';
import { sniffImageMime } from './image-resources.ts';

/** The brand id goes into the content control tag `docx-brand:<id>`. */
const BRAND_ID = /^[a-z0-9-]{1,64}$/u;
const HEX_COLOR = /^[0-9A-Fa-f]{6}$/u;
/** Word refuses a font name longer than 31 characters. */
const MAX_FONT_NAME_LENGTH = 31;
/** Control characters, and the characters that can break out of a CSS or markup context. */
const FONT_NAME_FORBIDDEN = /[\u0000-\u001f\u007f;{}<>"\\]/u;
/** C0 and C1 controls, line and paragraph separators, non-characters, and lone surrogates. */
const TEXT_REMOVED =
  /[\u0000-\u001f\u007f-\u009f\u2028\u2029\ufffe\uffff]|[\ud800-\udbff](?![\udc00-\udfff])|(?<![\ud800-\udbff])[\udc00-\udfff]/gu;
const MAX_NAME_LENGTH = 255;
const MAX_ALT_TEXT_LENGTH = 500;
const MAX_TEXT_LINES = 8;
const MAX_TEXT_LINE_LENGTH = 500;
const MAX_ACCENTS = 4;
/** The logo byte cap: 2 MB. */
export const MAX_BRAND_LOGO_BYTES = 2 * 1024 * 1024;
/** The logo height cap in points. */
export const MAX_BRAND_LOGO_HEIGHT_PT = 200;

export type PackageBrandLogoPlacement = 'header-left' | 'header-center' | 'header-right';
export type PackageBrandAlign = 'left' | 'center' | 'right';
export type PackageBrandPageNumber = 'none' | 'page' | 'page-of-pages';

/** Brand colors as upper-case `RRGGBB`. Null keeps the theme value. */
export interface PackageBrandColors {
  readonly primary: string;
  readonly secondary: string | null;
  /** `accent3` to `accent6` in order, at most four. */
  readonly accents: readonly string[];
  readonly text: string | null;
  readonly hyperlink: string | null;
}

export interface PackageBrandFonts {
  readonly headings: string;
  readonly body: string;
}

export interface PackageBrandLogo {
  readonly bytes: Uint8Array;
  readonly mime: 'image/png' | 'image/jpeg';
  /** Clamped to the content width and to {@link MAX_BRAND_LOGO_HEIGHT_PT}, aspect ratio kept. */
  readonly widthPt: number;
  readonly heightPt: number;
  readonly placement: PackageBrandLogoPlacement;
  readonly altText: string;
}

export interface PackageBrandFurniture {
  /** Control characters removed. */
  readonly lines: readonly string[];
  readonly align: PackageBrandAlign;
  /** Upper-case `RRGGBB`, or null for the brand text color. */
  readonly colorHex: string | null;
  readonly rule: boolean;
  readonly pageNumber: PackageBrandPageNumber;
}

/** A checked brand, as the brand package write reads it. */
export interface PackageBrandWrite {
  readonly id: string;
  readonly name: string;
  readonly colors: PackageBrandColors;
  readonly fonts: PackageBrandFonts;
  readonly logo: PackageBrandLogo | null;
  readonly header: PackageBrandFurniture | null;
  readonly footer: PackageBrandFurniture | null;
  readonly locked: boolean;
}

export type PackageBrandValidation =
  | { readonly ok: true; readonly write: PackageBrandWrite }
  | { readonly ok: false; readonly field: string; readonly reason: string };

class BrandRefusal extends Error {
  constructor(
    readonly field: string,
    readonly detail: string
  ) {
    super(`${field} ${detail}`);
  }
}

function refuse(field: string, detail: string): never {
  throw new BrandRefusal(field, detail);
}

type Fields = Readonly<Record<string, unknown>>;

function record(value: unknown, field: string): Fields {
  if (typeof value !== 'object' || value === null || Array.isArray(value))
    refuse(field, 'must be an object');
  return value as Fields;
}

function optionalRecord(value: unknown, field: string): Fields | null {
  return value === undefined || value === null ? null : record(value, field);
}

/** Removes the characters that cannot go into WordprocessingML text. */
function cleanText(value: string): string {
  return value.replace(TEXT_REMOVED, '');
}

function text(value: unknown, field: string, maxLength: number): string {
  if (typeof value !== 'string') refuse(field, 'must be a string');
  const cleaned = cleanText(value);
  if (cleaned.length > maxLength) refuse(field, `is longer than ${maxLength} characters`);
  return cleaned;
}

function color(value: unknown, field: string): string {
  if (typeof value !== 'string' || !HEX_COLOR.test(value)) refuse(field, 'must be RRGGBB');
  return value.toUpperCase();
}

function optionalColor(value: unknown, field: string): string | null {
  return value === undefined || value === null ? null : color(value, field);
}

function fontName(value: unknown, field: string): string {
  if (typeof value !== 'string') refuse(field, 'must be a string');
  const name = value.trim();
  if (name.length === 0 || name.length > MAX_FONT_NAME_LENGTH)
    refuse(field, `must have 1 to ${MAX_FONT_NAME_LENGTH} characters`);
  if (FONT_NAME_FORBIDDEN.test(name)) refuse(field, 'holds a character a font name cannot use');
  return name;
}

function oneOf<T extends string>(
  value: unknown,
  field: string,
  allowed: readonly T[],
  fallback: T
): T {
  if (value === undefined || value === null) return fallback;
  if (typeof value !== 'string' || !(allowed as readonly string[]).includes(value))
    refuse(field, `must be one of ${allowed.map((item) => `'${item}'`).join(', ')}`);
  return value as T;
}

function flag(value: unknown, field: string, fallback: boolean): boolean {
  if (value === undefined || value === null) return fallback;
  if (typeof value !== 'boolean') refuse(field, 'must be a boolean');
  return value;
}

function positiveSize(value: unknown, field: string): number {
  if (typeof value !== 'number' || !Number.isFinite(value) || value <= 0)
    refuse(field, 'must be a finite positive number');
  return value;
}

/** A Uint8Array from any realm: `instanceof` is false for an array made in another window. */
function isByteArray(value: unknown): value is Uint8Array {
  return (
    ArrayBuffer.isView(value) && Object.prototype.toString.call(value) === '[object Uint8Array]'
  );
}

function colors(value: unknown): PackageBrandColors {
  const fields = record(value, 'colors');
  let accents: string[] = [];
  if (fields.accents !== undefined && fields.accents !== null) {
    if (!Array.isArray(fields.accents)) refuse('colors.accents', 'must be an array');
    if (fields.accents.length > MAX_ACCENTS)
      refuse('colors.accents', `has more than ${MAX_ACCENTS} colors`);
    accents = fields.accents.map((item: unknown, index) => color(item, `colors.accents[${index}]`));
  }
  return {
    primary: color(fields.primary, 'colors.primary'),
    secondary: optionalColor(fields.secondary, 'colors.secondary'),
    accents,
    text: optionalColor(fields.text, 'colors.text'),
    hyperlink: optionalColor(fields.hyperlink, 'colors.hyperlink'),
  };
}

function fonts(value: unknown): PackageBrandFonts {
  const fields = record(value, 'fonts');
  return {
    headings: fontName(fields.headings, 'fonts.headings'),
    body: fontName(fields.body, 'fonts.body'),
  };
}

function logo(value: unknown, brandName: string, maxWidthPt: number): PackageBrandLogo | null {
  const fields = optionalRecord(value, 'logo');
  if (!fields) return null;
  if (!isByteArray(fields.data)) refuse('logo.data', 'must be a Uint8Array');
  const bytes = fields.data;
  if (bytes.length > MAX_BRAND_LOGO_BYTES) refuse('logo.data', 'is larger than 2 MB');
  const mime = sniffImageMime(bytes);
  if (mime !== 'image/png' && mime !== 'image/jpeg') refuse('logo.data', 'is not a PNG or JPEG');
  if (!validateEmbeddedImageBytes(bytes, mime)) refuse('logo.data', 'is not a readable picture');
  const width = positiveSize(fields.widthPt, 'logo.widthPt');
  const height = positiveSize(fields.heightPt, 'logo.heightPt');
  const scale = Math.min(1, maxWidthPt / width, MAX_BRAND_LOGO_HEIGHT_PT / height);
  const altText =
    fields.altText === undefined || fields.altText === null
      ? brandName
      : text(fields.altText, 'logo.altText', MAX_ALT_TEXT_LENGTH);
  return {
    bytes,
    mime,
    widthPt: width * scale,
    heightPt: height * scale,
    placement: oneOf(
      fields.placement,
      'logo.placement',
      ['header-left', 'header-center', 'header-right'],
      'header-left'
    ),
    altText,
  };
}

function furniture(value: unknown, field: string): PackageBrandFurniture | null {
  const fields = optionalRecord(value, field);
  if (!fields) return null;
  let lines: string[] = [];
  if (fields.lines !== undefined && fields.lines !== null) {
    if (!Array.isArray(fields.lines)) refuse(`${field}.lines`, 'must be an array');
    if (fields.lines.length > MAX_TEXT_LINES)
      refuse(`${field}.lines`, `has more than ${MAX_TEXT_LINES} lines`);
    lines = fields.lines.map((line: unknown, index) =>
      text(line, `${field}.lines[${index}]`, MAX_TEXT_LINE_LENGTH)
    );
  }
  return {
    lines,
    align: oneOf(fields.align, `${field}.align`, ['left', 'center', 'right'], 'left'),
    colorHex: optionalColor(fields.color, `${field}.color`),
    rule: flag(fields.rule, `${field}.rule`, false),
    pageNumber: oneOf(
      fields.pageNumber,
      `${field}.pageNumber`,
      ['none', 'page', 'page-of-pages'],
      'none'
    ),
  };
}

/**
 * Checks a host brand and returns the write the brand package op reads, or the first field
 * that is not valid. `maxLogoWidthPt` is the narrowest content width of the document's
 * sections; the logo is clamped to it.
 */
export function validatePackageBrand(
  brand: unknown,
  maxLogoWidthPt: number
): PackageBrandValidation {
  try {
    const fields = record(brand, 'brand');
    if (typeof fields.id !== 'string' || !BRAND_ID.test(fields.id))
      refuse('id', 'must match ^[a-z0-9-]{1,64}$');
    const name = text(fields.name, 'name', MAX_NAME_LENGTH).trim();
    if (name.length === 0) refuse('name', 'must not be empty');
    const widthCap = Number.isFinite(maxLogoWidthPt) && maxLogoWidthPt > 0 ? maxLogoWidthPt : 1;
    return {
      ok: true,
      write: {
        id: fields.id,
        name,
        colors: colors(fields.colors),
        fonts: fonts(fields.fonts),
        logo: logo(fields.logo, name, widthCap),
        header: furniture(fields.header, 'header'),
        footer: furniture(fields.footer, 'footer'),
        locked: flag(fields.locked, 'locked', true),
      },
    };
  } catch (error) {
    if (error instanceof BrandRefusal)
      return { ok: false, field: error.field, reason: error.message };
    throw error;
  }
}
