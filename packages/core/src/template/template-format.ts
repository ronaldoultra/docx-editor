// Value formatting for template fill (design D6, `report-template-fill` requirement "Value
// formatting").
//
// `number` and `currency` go through `Intl.NumberFormat`. `date` reads an ISO 8601 string with
// a linear scan (no regex, no `Date.parse`) and writes the closed token set of the schema
// pattern; month names come from `Intl.DateTimeFormat` parts. A date keeps the wall-clock time
// it was written with, so the output never depends on the time zone of the host.
//
// A value whose type does not match its format gives `type-mismatch`, and the field is empty.

import type { TemplateDatePart } from './template-date-pattern.ts';
import type { TemplateFieldFormat } from './template-schema.ts';

/** The locale when neither the options nor the schema name one. */
export const DEFAULT_TEMPLATE_LOCALE = 'pt-BR';

/** The longest ISO 8601 date string the formatter reads. */
const MAX_DATE_TEXT_LENGTH = 64;

/** The result of `formatTemplateValue`. */
export type TemplateFormatResult =
  | { readonly ok: true; readonly text: string }
  | { readonly ok: false; readonly code: 'type-mismatch'; readonly detail: string };

/** A canonical BCP 47 tag, or null. `Intl` parses the tag. */
function canonicalLocale(value: unknown): string | null {
  if (typeof value !== 'string' || value.length === 0 || value.length > 64) return null;
  try {
    return Intl.getCanonicalLocales(value)[0] ?? null;
  } catch {
    return null;
  }
}

/**
 * The fill locale: the options locale, else the schema locale, else `pt-BR`. An invalid tag
 * falls through to the next source.
 */
export function resolveTemplateLocale(optionLocale?: unknown, schemaLocale?: unknown): string {
  return canonicalLocale(optionLocale) ?? canonicalLocale(schemaLocale) ?? DEFAULT_TEMPLATE_LOCALE;
}

/** The most formatters kept. A fill uses a few; the cap bounds a host that varies locales. */
const MAX_CACHED_FORMATTERS = 64;
const numberFormatters = new Map<string, Intl.NumberFormat>();
const monthFormatters = new Map<string, Intl.DateTimeFormat>();

function cached<T>(cache: Map<string, T>, key: string, create: () => T): T {
  const hit = cache.get(key);
  if (hit) return hit;
  const value = create();
  if (cache.size >= MAX_CACHED_FORMATTERS) cache.clear();
  cache.set(key, value);
  return value;
}

function numberFormatter(
  locale: string,
  decimals: number | undefined,
  currency?: string
): Intl.NumberFormat {
  return cached(numberFormatters, `${locale}|${decimals ?? ''}|${currency ?? ''}`, () => {
    const options: Intl.NumberFormatOptions = currency ? { style: 'currency', currency } : {};
    if (decimals !== undefined) {
      options.minimumFractionDigits = decimals;
      options.maximumFractionDigits = decimals;
    }
    return new Intl.NumberFormat(locale, options);
  });
}

function mismatch(detail: string): TemplateFormatResult {
  return { ok: false, code: 'type-mismatch', detail };
}

function isFiniteNumber(value: unknown): value is number {
  return typeof value === 'number' && Number.isFinite(value);
}

/** The parts of an ISO 8601 date or date-time, as written. */
export interface TemplateDateValue {
  readonly year: number;
  readonly month: number;
  readonly day: number;
  readonly hour: number;
  readonly minute: number;
  readonly second: number;
}

function digitsAt(text: string, start: number, count: number): number | null {
  if (start + count > text.length) return null;
  let value = 0;
  for (let index = start; index < start + count; index += 1) {
    const code = text.charCodeAt(index);
    if (code < 0x30 || code > 0x39) return null;
    value = value * 10 + (code - 0x30);
  }
  return value;
}

function daysInMonth(year: number, month: number): number {
  if (month === 2) return year % 4 === 0 && (year % 100 !== 0 || year % 400 === 0) ? 29 : 28;
  return month === 4 || month === 6 || month === 9 || month === 11 ? 30 : 31;
}

/** True when `text` from `index` is a valid zone suffix: `Z`, `±HH:mm`, or `±HHmm`. */
function isZoneSuffix(text: string, index: number): boolean {
  if (index === text.length) return true;
  const code = text.charCodeAt(index);
  if (code === 0x5a) return index + 1 === text.length; // Z
  if (code !== 0x2b && code !== 0x2d) return false; // + or -
  const hours = digitsAt(text, index + 1, 2);
  if (hours === null || hours > 23) return false;
  const colon = text.charCodeAt(index + 3) === 0x3a;
  const minutes = digitsAt(text, index + (colon ? 4 : 3), 2);
  return minutes !== null && minutes <= 59 && index + (colon ? 6 : 5) === text.length;
}

/**
 * Read an ISO 8601 date (`yyyy-MM-dd`) or date-time (`yyyy-MM-ddTHH:mm`, with optional
 * seconds, fraction, and zone). Returns the parts as written, or null for any other text.
 */
export function parseTemplateIsoDate(text: string): TemplateDateValue | null {
  if (text.length < 10 || text.length > MAX_DATE_TEXT_LENGTH) return null;
  const year = digitsAt(text, 0, 4);
  const month = digitsAt(text, 5, 2);
  const day = digitsAt(text, 8, 2);
  if (year === null || month === null || day === null) return null;
  if (text.charCodeAt(4) !== 0x2d || text.charCodeAt(7) !== 0x2d) return null;
  if (month < 1 || month > 12 || day < 1 || day > daysInMonth(year, month)) return null;
  if (text.length === 10) return { year, month, day, hour: 0, minute: 0, second: 0 };

  const separator = text.charCodeAt(10);
  if (separator !== 0x54 && separator !== 0x20) return null; // T or space
  const hour = digitsAt(text, 11, 2);
  const minute = digitsAt(text, 14, 2);
  if (hour === null || minute === null || text.charCodeAt(13) !== 0x3a) return null;
  if (hour > 23 || minute > 59) return null;
  let index = 16;
  let second = 0;
  if (text.charCodeAt(index) === 0x3a) {
    const read = digitsAt(text, index + 1, 2);
    if (read === null || read > 59) return null;
    second = read;
    index += 3;
    if (text.charCodeAt(index) === 0x2e) {
      index += 1;
      const start = index;
      while (index < text.length && digitsAt(text, index, 1) !== null) index += 1;
      if (index === start) return null;
    }
  }
  return isZoneSuffix(text, index) ? { year, month, day, hour, minute, second } : null;
}

function pad(value: number, width: number): string {
  return String(value).padStart(width, '0');
}

function monthName(locale: string, month: number, style: 'short' | 'long'): string {
  const formatter = cached(
    monthFormatters,
    `${locale}|${style}`,
    () => new Intl.DateTimeFormat(locale, { month: style, timeZone: 'UTC' })
  );
  // Mid-month noon UTC, so no zone or calendar edge moves the month.
  const parts = formatter.formatToParts(Date.UTC(2000, month - 1, 15, 12));
  return parts.find((part) => part.type === 'month')?.value ?? pad(month, 2);
}

/** Write a date with a parsed schema pattern. */
export function formatTemplateDate(
  date: TemplateDateValue,
  parts: readonly TemplateDatePart[],
  locale: string
): string {
  let text = '';
  for (const part of parts) {
    if (part.kind === 'literal') {
      text += part.text;
      continue;
    }
    switch (part.token) {
      case 'd':
        text += String(date.day);
        break;
      case 'dd':
        text += pad(date.day, 2);
        break;
      case 'M':
        text += String(date.month);
        break;
      case 'MM':
        text += pad(date.month, 2);
        break;
      case 'MMM':
        text += monthName(locale, date.month, 'short');
        break;
      case 'MMMM':
        text += monthName(locale, date.month, 'long');
        break;
      case 'yy':
        text += pad(date.year % 100, 2);
        break;
      case 'yyyy':
        text += pad(date.year, 4);
        break;
      case 'H':
        text += String(date.hour);
        break;
      case 'HH':
        text += pad(date.hour, 2);
        break;
      case 'mm':
        text += pad(date.minute, 2);
        break;
      case 'ss':
        text += pad(date.second, 2);
        break;
    }
  }
  return text;
}

/** The pattern of a date field with no declared pattern. */
const DEFAULT_DATE_PARTS: readonly TemplateDatePart[] = Object.freeze([
  { kind: 'token', token: 'dd' },
  { kind: 'literal', text: '/' },
  { kind: 'token', token: 'MM' },
  { kind: 'literal', text: '/' },
  { kind: 'token', token: 'yyyy' },
]);

function formatText(value: unknown): TemplateFormatResult {
  if (typeof value === 'string') return { ok: true, text: value };
  if (isFiniteNumber(value) || typeof value === 'boolean' || typeof value === 'bigint') {
    return { ok: true, text: String(value) };
  }
  return mismatch(`text-got-${valueKind(value)}`);
}

function valueKind(value: unknown): string {
  if (value === null) return 'null';
  if (Array.isArray(value)) return 'array';
  if (typeof value === 'number') return Number.isFinite(value) ? 'number' : 'non-finite-number';
  return typeof value;
}

/**
 * Format a field value by its schema format. A field with no schema entry is `text`: a string
 * shows as is, and a finite number, a boolean, or a bigint shows through `String`. Every
 * other type, an object or an array, gives `type-mismatch`.
 *
 * The caller handles a missing value (`undefined` or `null`) before it formats.
 */
export function formatTemplateValue(
  value: unknown,
  format: TemplateFieldFormat | undefined,
  locale: string
): TemplateFormatResult {
  if (!format || format.type === 'text') return formatText(value);
  switch (format.type) {
    case 'number':
      if (!isFiniteNumber(value)) return mismatch(`number-got-${valueKind(value)}`);
      return { ok: true, text: numberFormatter(locale, format.decimals).format(value) };
    case 'currency':
      if (!isFiniteNumber(value)) return mismatch(`currency-got-${valueKind(value)}`);
      return {
        ok: true,
        text: numberFormatter(locale, format.decimals, format.currency).format(value),
      };
    case 'date': {
      if (typeof value !== 'string') return mismatch(`date-got-${valueKind(value)}`);
      const date = parseTemplateIsoDate(value);
      if (!date) return mismatch('date-not-iso-8601');
      return {
        ok: true,
        text: formatTemplateDate(date, format.patternParts ?? DEFAULT_DATE_PARTS, locale),
      };
    }
    case 'boolean':
      if (typeof value !== 'boolean') return mismatch(`boolean-got-${valueKind(value)}`);
      return {
        ok: true,
        text: value ? (format.trueLabel ?? 'true') : (format.falseLabel ?? 'false'),
      };
    case 'image':
      return mismatch('image-field-not-text');
  }
}
