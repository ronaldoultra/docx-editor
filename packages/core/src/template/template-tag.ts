// The `dx:` tag grammar and the data path grammar of report templates.
//
// Every tag and every path comes from a DOCX that the sender controls. The parsers scan each
// string once, left to right, by character code, with no regex, so the cost is linear in the
// input and an input over the length cap is refused before the scan.

import {
  isComparisonOperatorStart,
  parseTemplateComparison,
  type TemplateComparison,
  type TemplateComparisonFailure,
} from './template-condition.ts';

/** The aggregate kinds: each computes one value over the items of a list at fill time. */
export type TemplateAggregateKind = 'sum' | 'count' | 'avg' | 'min' | 'max';

/** The marker kinds a `dx:` tag can name. Tags are part of the public template contract. */
export type TemplateMarkerKind =
  'field' | 'list' | 'if' | 'unless' | 'image' | TemplateAggregateKind | 'sys';

/** The names a `dx:sys:<name>` tag can give: values that do not come from the host data. */
export type TemplateSystemFieldName = 'now';

/** The system field names, in the order the spec lists them. */
export const TEMPLATE_SYSTEM_FIELD_NAMES: readonly TemplateSystemFieldName[] = Object.freeze([
  'now',
]);

/** The aggregate kinds, in the order the spec lists them. */
export const TEMPLATE_AGGREGATE_KINDS: readonly TemplateAggregateKind[] = Object.freeze([
  'sum',
  'count',
  'avg',
  'min',
  'max',
]);

/** The marker kinds, in the order the specs list them. */
export const TEMPLATE_MARKER_KINDS: readonly TemplateMarkerKind[] = Object.freeze([
  'field',
  'list',
  'if',
  'unless',
  'image',
  ...TEMPLATE_AGGREGATE_KINDS,
  'sys',
]);

/** True for `sum`, `count`, `avg`, `min`, and `max`. */
export function isTemplateAggregateKind(kind: string): kind is TemplateAggregateKind {
  return kind === 'sum' || kind === 'count' || kind === 'avg' || kind === 'min' || kind === 'max';
}

/** The longest data path, in UTF-16 code units, including a `$.` prefix. */
export const MAX_TEMPLATE_PATH_LENGTH = 256;

/** The most segments a data path can have, not counting a `$.` prefix. */
export const MAX_TEMPLATE_PATH_SEGMENTS = 8;

/** Segment names that could reach an object prototype. A path that names one is invalid. */
const FORBIDDEN_SEGMENTS: ReadonlySet<string> = new Set(['__proto__', 'constructor', 'prototype']);

/** The prefix that makes a content control tag a template marker. Case-sensitive. */
export const TEMPLATE_TAG_PREFIX = 'dx:';

/** A data path after a successful parse. */
export interface TemplateDataPath {
  /** The path as written, including a `$.` prefix. */
  readonly text: string;
  /** True when the path starts with `$.` and so resolves against the root data object. */
  readonly root: boolean;
  /** The segments, without the `$.` prefix. One to eight entries. */
  readonly segments: readonly string[];
}

/** Why a data path is invalid. */
export type TemplatePathFailure =
  | 'empty'
  | 'too-long'
  | 'too-many-segments'
  | 'empty-segment'
  | 'invalid-character'
  | 'forbidden-segment';

/** The result of `parseTemplateDataPath`. */
export type TemplatePathParse =
  | { readonly ok: true; readonly path: TemplateDataPath }
  | { readonly ok: false; readonly reason: TemplatePathFailure };

/** The result of `parseTemplateTag`. */
export type TemplateTagParse =
  /** The tag does not start with `dx:`. The control is not a marker. */
  | { readonly status: 'not-marker' }
  /** A valid marker. */
  | {
      readonly status: 'marker';
      readonly kind: TemplateMarkerKind;
      readonly path: TemplateDataPath;
      /** The comparison of a `dx:if` or `dx:unless` tag, such as `<0`. Absent for a truthy test. */
      readonly comparison?: TemplateComparison;
    }
  /** The tag starts with `dx:`, but the kind is not one of `TEMPLATE_MARKER_KINDS`. */
  | { readonly status: 'unknown-kind'; readonly kind: string }
  /** The kind is valid, but the path is not. */
  | {
      readonly status: 'invalid-path';
      readonly kind: TemplateMarkerKind;
      readonly reason: TemplatePathFailure;
    }
  /** A `dx:if` or `dx:unless` tag with a valid path and a comparison that does not parse. */
  | {
      readonly status: 'invalid-comparison';
      readonly kind: 'if' | 'unless';
      readonly path: TemplateDataPath;
      readonly reason: TemplateComparisonFailure;
    }
  /** A `dx:sys` tag whose name is not one of `TEMPLATE_SYSTEM_FIELD_NAMES`. */
  | { readonly status: 'unknown-system-field'; readonly kind: 'sys'; readonly name: string };

const CODE_DOLLAR = 0x24;
const CODE_DOT = 0x2e;
const CODE_UNDERSCORE = 0x5f;
const CODE_COLON = 0x3a;

function isLetterOrUnderscore(code: number): boolean {
  return (
    (code >= 0x41 && code <= 0x5a) || // A-Z
    (code >= 0x61 && code <= 0x7a) || // a-z
    code === CODE_UNDERSCORE
  );
}

function isDigit(code: number): boolean {
  return code >= 0x30 && code <= 0x39;
}

function pathFailure(reason: TemplatePathFailure): TemplatePathParse {
  return { ok: false, reason };
}

/**
 * Parse a data path: one to eight `.`-separated segments, each `[A-Za-z_][A-Za-z0-9_]*`, at
 * most 256 characters in all. A `$.` prefix marks a path that resolves against the root data
 * object. The segments `__proto__`, `constructor`, and `prototype` are invalid.
 */
export function parseTemplateDataPath(text: string): TemplatePathParse {
  if (text.length === 0) return pathFailure('empty');
  if (text.length > MAX_TEMPLATE_PATH_LENGTH) return pathFailure('too-long');

  const root = text.charCodeAt(0) === CODE_DOLLAR;
  let index = 0;
  if (root) {
    if (text.length < 2 || text.charCodeAt(1) !== CODE_DOT) return pathFailure('invalid-character');
    index = 2;
  }
  if (index === text.length) return pathFailure('empty-segment');

  const segments: string[] = [];
  let start = index;
  for (; index <= text.length; index += 1) {
    const atEnd = index === text.length;
    const code = atEnd ? CODE_DOT : text.charCodeAt(index);
    if (code === CODE_DOT) {
      if (index === start) return pathFailure('empty-segment');
      if (segments.length === MAX_TEMPLATE_PATH_SEGMENTS) return pathFailure('too-many-segments');
      const segment = text.slice(start, index);
      if (FORBIDDEN_SEGMENTS.has(segment)) return pathFailure('forbidden-segment');
      segments.push(segment);
      start = index + 1;
      continue;
    }
    const valid =
      index === start ? isLetterOrUnderscore(code) : isLetterOrUnderscore(code) || isDigit(code);
    if (!valid) return pathFailure('invalid-character');
  }

  return { ok: true, path: Object.freeze({ text, root, segments: Object.freeze(segments) }) };
}

function markerKindOf(text: string): TemplateMarkerKind | null {
  switch (text) {
    case 'field':
    case 'list':
    case 'if':
    case 'unless':
    case 'image':
    case 'sum':
    case 'count':
    case 'avg':
    case 'min':
    case 'max':
    case 'sys':
      return text;
    default:
      return null;
  }
}

/** The path of `dx:sys:now`: one segment that never resolves against the data. */
const NOW_PATH: TemplateDataPath = Object.freeze({
  text: 'now',
  root: false,
  segments: Object.freeze(['now']),
});

/** The longest system field name a parse result copies. Tags come from the file. */
const MAX_SYSTEM_NAME_TEXT = MAX_TEMPLATE_PATH_LENGTH;

/**
 * Parse the name of a `dx:sys` tag. The name is a fixed word, not a data path, so a data key
 * with the same name never changes it.
 */
function parseSystemField(name: string): TemplateTagParse {
  if (name === 'now') return { status: 'marker', kind: 'sys', path: NOW_PATH };
  return {
    status: 'unknown-system-field',
    kind: 'sys',
    name: name.slice(0, MAX_SYSTEM_NAME_TEXT),
  };
}

/** The longest kind name. A tag whose kind part is longer cannot name a known kind. */
const MAX_KIND_LENGTH = 6;

/**
 * Parse a content control tag. A tag that does not start with `dx:` is not a marker. The
 * prefix and the kind are case-sensitive. The kind ends at the second `:`, and the rest of
 * the tag is the data path. For `dx:if` and `dx:unless`, the path ends at the first `=`, `!`,
 * `<`, or `>`, none of which a path can hold, and the rest is a comparison (design D3). For
 * `dx:sys`, the rest is a system field name, such as `now`.
 */
export function parseTemplateTag(tag: string): TemplateTagParse {
  if (!tag.startsWith(TEMPLATE_TAG_PREFIX)) return { status: 'not-marker' };

  const kindStart = TEMPLATE_TAG_PREFIX.length;
  // Look for the kind separator only as far as the longest kind, so a long tag with no
  // second `:` costs a bounded scan here and one bounded path scan after it.
  const limit = Math.min(tag.length, kindStart + MAX_KIND_LENGTH + 1);
  let separator = -1;
  for (let index = kindStart; index < limit; index += 1) {
    if (tag.charCodeAt(index) === CODE_COLON) {
      separator = index;
      break;
    }
  }
  if (separator < 0) {
    return { status: 'unknown-kind', kind: tag.slice(kindStart, limit) };
  }

  const kindText = tag.slice(kindStart, separator);
  const kind = markerKindOf(kindText);
  if (kind === null) return { status: 'unknown-kind', kind: kindText };

  const rest = tag.slice(separator + 1);
  if (kind === 'sys') return parseSystemField(rest);
  let pathEnd = rest.length;
  if (kind === 'if' || kind === 'unless') {
    for (let index = 0; index < rest.length; index += 1) {
      if (isComparisonOperatorStart(rest.charCodeAt(index))) {
        pathEnd = index;
        break;
      }
    }
  }
  const parsed = parseTemplateDataPath(rest.slice(0, pathEnd));
  if (!parsed.ok) return { status: 'invalid-path', kind, reason: parsed.reason };
  if (pathEnd === rest.length) return { status: 'marker', kind, path: parsed.path };

  const comparison = parseTemplateComparison(rest.slice(pathEnd));
  if (!comparison.ok) {
    return {
      status: 'invalid-comparison',
      kind: kind as 'if' | 'unless',
      path: parsed.path,
      reason: comparison.reason,
    };
  }
  return { status: 'marker', kind, path: parsed.path, comparison: comparison.comparison };
}
