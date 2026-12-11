// Template keyword placeholders, such as `{{ person }}`, with no UI: find them in every story,
// replace them from a map of values in one undo step, and insert new ones at the selection.
//
// Document text is attacker-controlled. The scan uses `indexOf` only, so it runs in linear time
// for any delimiters, and value lookups read own properties only.

import type { HighlightRange } from '@docx-editor.dev/core/contracts/editor';
import { acceptedTextRanges, type DocxEditorInstance } from '@docx-editor.dev/core/editor';

/** The delimiters and key matching of the keyword helpers. @public */
export interface DocxKeywordOptions {
  /** The text that opens a placeholder. Default: `'{{'`. An empty string throws `RangeError`. */
  readonly open?: string;
  /** The text that closes a placeholder. Default: `'}}'`. An empty string throws `RangeError`. */
  readonly close?: string;
  /**
   * Whether `{{ Person }}` and `{{ person }}` are different keys. Default: `true`. When it is
   * `false`, keys of the document and of the values compare in lower case.
   */
  readonly caseSensitive?: boolean;
}

/** One keyword placeholder in the open document. @public */
export interface DocxKeywordMatch {
  /** The key name without delimiters and surrounding whitespace, such as `person`. */
  readonly key: string;
  /** The placeholder text as the document holds it, such as `{{ person }}`. */
  readonly raw: string;
  /** The `ParagraphText.blockId` of the paragraph that holds the placeholder. */
  readonly blockId: string;
  /** UTF-16 offset of the placeholder in `ParagraphText.acceptedText`. */
  readonly start: number;
  /** Number of UTF-16 code units of `raw`. */
  readonly length: number;
  /**
   * The model ranges of the placeholder, for `setHighlights()` and `selectMatch()`. A tracked
   * deletion inside the placeholder gives more than one range.
   */
  readonly ranges: readonly HighlightRange[];
}

/** A placeholder that {@link replaceDocxKeywords} did not replace, and why. @public */
export interface DocxKeywordRefusal {
  /** The placeholder that stays in the document. */
  readonly match: DocxKeywordMatch;
  /**
   * Why it stays, as a value to branch on: an `ExecErrorCode` from the engine, such as
   * `locked` or `invalidArgs`, or `readOnly` when the editor is not editable.
   */
  readonly code: string;
  /** A developer-facing explanation. Do not show it to a person. */
  readonly reason: string;
}

/**
 * One value that {@link replaceDocxKeywords} wrote, and where it is. Pass these entries to
 * `restoreDocxKeywords` to put the placeholders back.
 *
 * @public
 */
export interface DocxKeywordApplied {
  /** The key of the replaced placeholder, as the document held it. */
  readonly key: string;
  /** The placeholder text that the value replaced, such as `{{ person }}`. */
  readonly raw: string;
  /** The value written in place of `raw`. */
  readonly value: string;
  /** The `ParagraphText.blockId` of the paragraph that holds the value. */
  readonly blockId: string;
  /** UTF-16 offset of the value in `paragraphText`. */
  readonly start: number;
  /** The `ParagraphText.acceptedText` of the paragraph that `start` refers to. */
  readonly paragraphText: string;
}

/** What {@link replaceDocxKeywords} did. @public */
export interface DocxKeywordReplaceOutcome {
  /** The number of placeholders replaced. */
  readonly replaced: number;
  /** The number of placeholders with a value that stay in the document. See `refused`. */
  readonly skipped: number;
  /** Keys of the document without a value, once each, in document order. */
  readonly missingKeys: readonly string[];
  /** One entry for each skipped placeholder. */
  readonly refused: readonly DocxKeywordRefusal[];
  /** One entry for each replaced placeholder, in document order, located after all writes. */
  readonly applied: readonly DocxKeywordApplied[];
}

/**
 * Replacement values by key, such as `{ person: 'JOÃO' }`. Only own properties of a plain
 * object count, so a document key such as `constructor` never reads `Object.prototype`.
 *
 * @public
 */
export type DocxKeywordValues = Readonly<Record<string, string>> | ReadonlyMap<string, string>;

const OBJECT_SENTINEL = '\uFFFC';
// A value with a paragraph mark, a line break, or an object cannot replace text in one run.
const INVALID_VALUE = /[\r\n\v\f\u2028\u2029\uFFFC]/;
const WHITESPACE = /\s/;

interface ResolvedOptions {
  readonly open: string;
  readonly close: string;
  readonly caseSensitive: boolean;
}

function resolveOptions(options: DocxKeywordOptions | undefined): ResolvedOptions {
  const open = options?.open ?? '{{';
  const close = options?.close ?? '}}';
  if (typeof open !== 'string' || open.length === 0) {
    throw new RangeError('The keyword open delimiter must be a non-empty string.');
  }
  if (typeof close !== 'string' || close.length === 0) {
    throw new RangeError('The keyword close delimiter must be a non-empty string.');
  }
  return { open, close, caseSensitive: options?.caseSensitive ?? true };
}

/** The key inside a placeholder, or `null` when the text between the delimiters is not one. */
function keyOf(inner: string, open: string): string | null {
  const key = inner.trim();
  if (key.length === 0) return null;
  if (WHITESPACE.test(key) || key.includes(open) || key.includes(OBJECT_SENTINEL)) return null;
  return key;
}

/**
 * The placeholders of one text, as `[start, end, key]`. Each step starts after the previous
 * candidate, and `lastIndexOf` reads only text that the next step skips, so the scan is linear.
 */
function scanText(text: string, open: string, close: string): [number, number, string][] {
  const found: [number, number, string][] = [];
  let from = 0;
  while (from < text.length) {
    let start = text.indexOf(open, from);
    if (start < 0) break;
    const closeAt = text.indexOf(close, start + open.length);
    if (closeAt < 0) break;
    // `{{ a {{ b }}` holds one placeholder: the one that opens last.
    const inner = text.lastIndexOf(open, closeAt - open.length);
    if (inner >= start + open.length) start = inner;
    const key = keyOf(text.slice(start + open.length, closeAt), open);
    if (key === null) {
      // The close delimiter can start the next placeholder when both delimiters are equal.
      from = closeAt;
      continue;
    }
    const end = closeAt + close.length;
    found.push([start, end, key]);
    from = end;
  }
  return found;
}

/**
 * Find keyword placeholders, such as `{{ person }}` or `{{person}}`, in every story of the open
 * document: the body, tables, content controls, headers, footers, notes and supported text
 * boxes. A placeholder that Word splits across runs reads as one. Tracked deletions do not
 * count, and a field or picture (U+FFFC) ends a placeholder.
 *
 * The result follows the order of `editor.getParagraphs()`. Read it again after a `change`
 * event.
 *
 * @example
 * ```ts
 * const keys = new Set(findDocxKeywords(editor).map((match) => match.key));
 * ```
 *
 * @public
 */
export function findDocxKeywords(
  editor: DocxEditorInstance,
  options?: DocxKeywordOptions
): readonly DocxKeywordMatch[] {
  const { open, close } = resolveOptions(options);
  const matches: DocxKeywordMatch[] = [];
  for (const paragraph of editor.getParagraphs()) {
    const text = paragraph.acceptedText;
    if (!text.includes(open)) continue;
    for (const [start, end, key] of scanText(text, open, close)) {
      const ranges = acceptedTextRanges(paragraph, start, end);
      if (ranges.length === 0) continue;
      matches.push({
        key,
        raw: text.slice(start, end),
        blockId: paragraph.blockId,
        start,
        length: end - start,
        ranges,
      });
    }
  }
  return matches;
}

/** A value lookup that reads own properties only. */
function valueLookup(
  values: DocxKeywordValues,
  caseSensitive: boolean
): (key: string) => string | undefined {
  const read = (value: unknown) => (typeof value === 'string' ? value : undefined);
  if (caseSensitive) {
    if (values instanceof Map) return (key) => read(values.get(key));
    const record = values as Readonly<Record<string, string>>;
    return (key) => (Object.hasOwn(record, key) ? read(record[key]) : undefined);
  }
  const folded = new Map<string, string>();
  const entries: Iterable<readonly [string, unknown]> =
    values instanceof Map
      ? values.entries()
      : Object.keys(values).map((name) => [name, (values as Record<string, unknown>)[name]]);
  for (const [name, value] of entries) {
    const folding = name.toLowerCase();
    const text = read(value);
    if (text !== undefined && !folded.has(folding)) folded.set(folding, text);
  }
  return (key) => folded.get(key.toLowerCase());
}

/**
 * Replace every placeholder whose key has a value, such as `{{ person }}` with `JOÃO` for
 * `{ person: 'JOÃO' }`, in one undo step. Each value takes the formatting of the first character
 * of its placeholder.
 *
 * The scan runs once before the first write, so a value that holds a placeholder stays as
 * written. Placeholders without a value stay, and their keys are in `missingKeys`. Locked
 * content, a value with a line break or U+FFFC, and a read-only editor skip the placeholder and
 * report it in `refused`. In suggesting mode each replacement is a tracked change.
 *
 * @example
 * ```ts
 * const outcome = replaceDocxKeywords(editor, { person: 'JOÃO' });
 * if (outcome.missingKeys.length > 0) askForValues(outcome.missingKeys);
 * ```
 *
 * @public
 */
export function replaceDocxKeywords(
  editor: DocxEditorInstance,
  values: DocxKeywordValues,
  options?: DocxKeywordOptions
): DocxKeywordReplaceOutcome {
  const resolved = resolveOptions(options);
  const lookup = valueLookup(values, resolved.caseSensitive);
  const fold = (key: string) => (resolved.caseSensitive ? key : key.toLowerCase());
  const missing = new Map<string, string>();
  const refused: DocxKeywordRefusal[] = [];
  const pending: { readonly match: DocxKeywordMatch; readonly text: string }[] = [];
  const editable = editor.snapshot().editable;
  for (const match of findDocxKeywords(editor, resolved)) {
    const text = lookup(match.key);
    if (text === undefined) {
      if (!missing.has(fold(match.key))) missing.set(fold(match.key), match.key);
    } else if (INVALID_VALUE.test(text)) {
      refused.push({
        match,
        code: 'invalidArgs',
        reason: 'The value holds a line break, a paragraph mark, or U+FFFC.',
      });
    } else if (!editable) {
      refused.push({ match, code: 'readOnly', reason: 'The editor is not editable.' });
    } else {
      pending.push({ match, text });
    }
  }

  const written: { readonly match: DocxKeywordMatch; readonly text: string }[] = [];
  if (pending.length > 0) {
    const historyGroup = editor.beginHistoryGroup();
    try {
      // From the end, so a write never moves the offsets of a placeholder before it.
      for (let index = pending.length - 1; index >= 0; index -= 1) {
        const { match, text } = pending[index]!;
        const result = writeMatch(editor, match, text, historyGroup);
        if (result.ok) written.push({ match, text });
        else refused.push({ match, code: result.code, reason: result.reason });
      }
    } finally {
      historyGroup.end();
    }
  }

  return {
    replaced: written.length,
    skipped: refused.length,
    missingKeys: [...missing.values()],
    refused,
    applied: appliedEntries(editor, written.reverse()),
  };
}

/**
 * The applied record of successful writes, given in document order. A write moves only the
 * later values of its own paragraph, by the length change of each earlier write there.
 */
function appliedEntries(
  editor: DocxEditorInstance,
  written: readonly { readonly match: DocxKeywordMatch; readonly text: string }[]
): DocxKeywordApplied[] {
  const shift = new Map<string, number>();
  const paragraphText = new Map<string, string>();
  const applied: DocxKeywordApplied[] = [];
  for (const { match, text } of written) {
    const { blockId } = match;
    const before = shift.get(blockId) ?? 0;
    shift.set(blockId, before + text.length - match.length);
    if (!paragraphText.has(blockId)) {
      paragraphText.set(blockId, editor.getParagraphText(blockId)?.acceptedText ?? '');
    }
    applied.push({
      key: match.key,
      raw: match.raw,
      value: text,
      blockId,
      start: match.start + before,
      paragraphText: paragraphText.get(blockId)!,
    });
  }
  return applied;
}

type WriteResult = { readonly ok: true } | { readonly ok: false; code: string; reason: string };

function writeMatch(
  editor: DocxEditorInstance,
  match: DocxKeywordMatch,
  text: string,
  historyGroup: ReturnType<DocxEditorInstance['beginHistoryGroup']>
): WriteResult {
  // One span replaces the whole token at once, so a tracked replacement strikes all of it.
  if (match.ranges.length === 1) {
    const result = editor.exec(
      { type: 'replaceMatch', match: match.ranges[0]!, text },
      { historyGroup }
    );
    if (result.ok) return result;
    if (result.code !== 'unsupported') return result;
  }
  // A text box, or a placeholder that a tracked deletion splits.
  return editor.exec(
    {
      type: 'replaceAcceptedText',
      match: {
        blockId: match.blockId,
        start: match.start,
        length: match.length,
        expectedText: match.raw,
      },
      text,
    },
    { historyGroup }
  );
}

/**
 * Replace one placeholder from {@link findDocxKeywords} with `text`, as one undo step. Returns
 * `false` when the editor is not editable, `text` is not valid, or the placeholder is gone.
 *
 * @internal
 */
export function replaceDocxKeywordMatch(
  editor: DocxEditorInstance,
  match: DocxKeywordMatch,
  text: string
): boolean {
  if (typeof text !== 'string' || INVALID_VALUE.test(text)) return false;
  if (!editor.snapshot().editable) return false;
  const historyGroup = editor.beginHistoryGroup();
  try {
    return writeMatch(editor, match, text, historyGroup).ok;
  } finally {
    historyGroup.end();
  }
}

/**
 * Insert the placeholder of `key`, such as `{{ person }}`, at the selection with the caret's
 * formatting, and focus the editor.
 *
 * Returns `false` and changes nothing when the editor is not editable, or when `key` is empty or
 * holds whitespace, a delimiter, a line break or U+FFFC.
 *
 * @example
 * ```ts
 * insertDocxKeyword(editor, 'person');
 * ```
 *
 * @public
 */
export function insertDocxKeyword(
  editor: DocxEditorInstance,
  key: string,
  options?: DocxKeywordOptions
): boolean {
  const { open, close } = resolveOptions(options);
  if (typeof key !== 'string') return false;
  const name = key.trim();
  if (keyOf(name, open) === null || name.includes(close) || INVALID_VALUE.test(name)) {
    return false;
  }
  if (!editor.snapshot().editable) return false;
  const result = editor.exec({ type: 'pasteWithoutFormatting', text: `${open} ${name} ${close}` });
  if (!result.ok || result.changed === false) return false;
  editor.focus();
  return true;
}
