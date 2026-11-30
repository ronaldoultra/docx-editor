// Put keyword placeholders back over the values that `replaceDocxKeywords` wrote, in one undo
// step. The engine checks each span with `expectedText`, so a restore never writes over text
// that the user changed. The applied entries follow the edits since the replacement.

import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import type { DocxKeywordApplied } from './keyword-replace';

/**
 * What an applied entry holds now: its `value`, its placeholder (`raw`), or other text
 * (`changed`).
 *
 * @internal
 */
export type DocxKeywordAppliedState = 'value' | 'raw' | 'changed';

/**
 * The window an edit changed, from a paragraph's text before and after: the common prefix and
 * suffix bound it. Several edits between two checks merge into one window that covers them all.
 *
 * Copied from `editWindow` and `mapThrough` in `packages/core/src/editor/text-highlights.ts`,
 * which are private to `core`.
 */
interface EditWindow {
  /** First changed offset, the same in both texts. */
  readonly from: number;
  /** End of the changed window in the OLD text. */
  readonly oldTo: number;
  /** Length change: new length minus old length. */
  readonly delta: number;
}

function editWindow(before: string, after: string): EditWindow {
  const shorter = Math.min(before.length, after.length);
  let prefix = 0;
  while (prefix < shorter && before.charCodeAt(prefix) === after.charCodeAt(prefix)) prefix += 1;
  let suffix = 0;
  while (
    suffix < shorter - prefix &&
    before.charCodeAt(before.length - 1 - suffix) === after.charCodeAt(after.length - 1 - suffix)
  ) {
    suffix += 1;
  }
  return { from: prefix, oldTo: before.length - suffix, delta: after.length - before.length };
}

/**
 * The shift of a range through an edit window. A range before the window keeps its offsets and
 * one after it shifts by the length change. One that the window overlaps keeps its offsets, so
 * the text check decides.
 */
function mapThrough(start: number, end: number, edit: EditWindow): number {
  if (end <= edit.from) return 0;
  if (start >= edit.oldTo) return edit.delta;
  return 0;
}

function stateIn(text: string, entry: DocxKeywordApplied): DocxKeywordAppliedState {
  // `value` first: a value equal to its placeholder reads as a value.
  if (text.startsWith(entry.value, entry.start)) return 'value';
  if (text.startsWith(entry.raw, entry.start)) return 'raw';
  return 'changed';
}

/** An applied entry mapped to the current text, and what it holds there. @internal */
export interface DocxKeywordAppliedMapping {
  readonly entry: DocxKeywordApplied;
  readonly state: DocxKeywordAppliedState;
}

/** The length of the text that an entry holds in `text`. A changed entry spans `value`. */
function heldLength(text: string, entry: DocxKeywordApplied): number {
  return stateIn(text, entry) === 'raw' ? entry.raw.length : entry.value.length;
}

/**
 * The new start and state of each entry when `after` is `before` with only the entries
 * toggled: each `value` or `raw` entry now reads its value or its placeholder, and all other
 * text is the same. `null` when `after` is not such a text. `entries` are sorted by `start`.
 * Each step compares a known span with `startsWith`, so the match runs in linear time.
 */
function matchToggles(
  before: string,
  entries: readonly DocxKeywordApplied[],
  after: string
): { start: number; state: DocxKeywordAppliedState }[] | null {
  const found: { start: number; state: DocxKeywordAppliedState }[] = [];
  let from = 0;
  let at = 0;
  for (let index = 0; index < entries.length; index += 1) {
    const entry = entries[index]!;
    if (entry.start < from) return null;
    const literal = before.slice(from, entry.start);
    if (!after.startsWith(literal, at)) return null;
    at += literal.length;
    const held = stateIn(before, entry);
    from = entry.start + heldLength(before, entry);
    if (held === 'changed') {
      // Text that the user changed is not a toggle; it must stay the same.
      const span = before.slice(entry.start, from);
      if (!after.startsWith(span, at)) return null;
      found.push({ start: at, state: 'changed' });
      at += span.length;
      continue;
    }
    const next = entries[index + 1];
    const following = before.slice(from, next ? next.start : before.length);
    const fits = (text: string) =>
      after.startsWith(text, at) && after.startsWith(following, at + text.length);
    // `value` first: a value equal to its placeholder reads as a value.
    const state: DocxKeywordAppliedState | null = fits(entry.value)
      ? 'value'
      : fits(entry.raw)
        ? 'raw'
        : null;
    if (state === null) return null;
    found.push({ start: at, state });
    at += state === 'value' ? entry.value.length : entry.raw.length;
  }
  const tail = before.slice(from);
  return after.length === at + tail.length && after.startsWith(tail, at) ? found : null;
}

/** Map the entries of one paragraph, all with the same `paragraphText`, to `current`. */
function mapParagraph(
  entries: readonly DocxKeywordApplied[],
  current: string | undefined
): DocxKeywordAppliedMapping[] {
  if (current === undefined) return entries.map((entry) => ({ entry, state: 'changed' }));
  const before = entries[0]!.paragraphText;
  if (current === before) {
    return entries.map((entry) => ({ entry, state: stateIn(current, entry) }));
  }
  const order = entries
    .map((_, index) => index)
    .sort((a, b) => entries[a]!.start - entries[b]!.start);
  const sorted = order.map((index) => entries[index]!);
  const toggles = matchToggles(before, sorted, current);
  const mapped: DocxKeywordAppliedMapping[] = new Array(entries.length);
  if (toggles !== null) {
    order.forEach((index, rank) => {
      const { start, state } = toggles[rank]!;
      mapped[index] = { entry: { ...entries[index]!, start, paragraphText: current }, state };
    });
    return mapped;
  }
  // Any other change is one edit window: several edits merge into one, so an entry that it
  // overlaps keeps its start and the state check decides.
  const edit = editWindow(before, current);
  entries.forEach((entry, index) => {
    const end = entry.start + heldLength(before, entry);
    const moved = {
      ...entry,
      start: entry.start + mapThrough(entry.start, end, edit),
      paragraphText: current,
    };
    mapped[index] = { entry: moved, state: stateIn(current, moved) };
  });
  return mapped;
}

/**
 * Map applied entries to the current text of their paragraphs, and read what each holds there.
 * The result has the order of `applied`. `textOf` returns the `acceptedText` of a paragraph, or
 * `undefined` when it no longer exists; its entries are then `changed`.
 *
 * The entries of one paragraph map together. When the text differs from the stored text only
 * where entries switched between value and placeholder, as after a replace, a restore, or
 * their undo, each entry gets its exact new start. Any other change maps through one edit window.
 *
 * @internal
 */
export function mapDocxKeywordsApplied(
  applied: readonly DocxKeywordApplied[],
  textOf: (blockId: string) => string | undefined
): readonly DocxKeywordAppliedMapping[] {
  const groups = new Map<string, Map<string, number[]>>();
  applied.forEach((entry, index) => {
    let byText = groups.get(entry.blockId);
    if (!byText) groups.set(entry.blockId, (byText = new Map()));
    const indices = byText.get(entry.paragraphText);
    if (indices) indices.push(index);
    else byText.set(entry.paragraphText, [index]);
  });
  const mapped: DocxKeywordAppliedMapping[] = new Array(applied.length);
  for (const [blockId, byText] of groups) {
    const current = textOf(blockId);
    for (const indices of byText.values()) {
      const results = mapParagraph(
        indices.map((index) => applied[index]!),
        current
      );
      indices.forEach((index, rank) => (mapped[index] = results[rank]!));
    }
  }
  return mapped;
}

/** An applied value that {@link restoreDocxKeywords} did not restore, and why. @public */
export interface DocxKeywordRestoreRefusal {
  /** The applied entry, mapped to the current text, whose value stays in the document. */
  readonly entry: DocxKeywordApplied;
  /**
   * Why it stays, as a value to branch on: `changed` when the text no longer reads the value,
   * `readOnly` when the editor is not editable, or an `ExecErrorCode` from the engine.
   */
  readonly code: string;
  /** A developer-facing explanation. Do not show it to a person. */
  readonly reason: string;
}

/** What {@link restoreDocxKeywords} did. @public */
export interface DocxKeywordRestoreOutcome {
  /** The number of values that now read their placeholder again. */
  readonly restored: number;
  /** The number of values that stay in the document. See `refused`. */
  readonly skipped: number;
  /** One entry for each skipped value. */
  readonly refused: readonly DocxKeywordRestoreRefusal[];
}

/**
 * Write the original placeholder text, such as `{{ person }}`, back over each value that
 * {@link replaceDocxKeywords} applied, in one undo step.
 *
 * Each entry first follows the edits since the replacement, so a value moved by text typed
 * before it still restores. A value that the user changed stays and is reported in `refused`
 * with the code `changed`. An entry that already reads its placeholder counts in neither
 * `restored` nor `skipped`. A read-only editor writes nothing. In suggesting mode each restore
 * is a tracked change.
 *
 * @example
 * ```ts
 * const replaced = replaceDocxKeywords(editor, { person: 'JOÃO' });
 * const restored = restoreDocxKeywords(editor, replaced.applied);
 * ```
 *
 * @public
 */
export function restoreDocxKeywords(
  editor: DocxEditorInstance,
  applied: readonly DocxKeywordApplied[]
): DocxKeywordRestoreOutcome {
  const editable = editor.snapshot().editable;
  const refused: DocxKeywordRestoreRefusal[] = [];
  const pending: DocxKeywordApplied[] = [];
  const mapped = mapDocxKeywordsApplied(
    applied,
    (blockId) => editor.getParagraphText(blockId)?.acceptedText
  );
  for (const { entry, state } of mapped) {
    if (state === 'raw') continue;
    if (state === 'changed') {
      refused.push({ entry, code: 'changed', reason: 'The text no longer reads the value.' });
    } else if (!editable) {
      refused.push({ entry, code: 'readOnly', reason: 'The editor is not editable.' });
    } else {
      pending.push(entry);
    }
  }

  let restored = 0;
  if (pending.length > 0) {
    const historyGroup = editor.beginHistoryGroup();
    try {
      // From the end, so a write never moves the offsets of a value before it.
      for (let index = pending.length - 1; index >= 0; index -= 1) {
        const entry = pending[index]!;
        const result = editor.exec(
          {
            type: 'replaceAcceptedText',
            match: {
              blockId: entry.blockId,
              start: entry.start,
              length: entry.value.length,
              expectedText: entry.value,
            },
            text: entry.raw,
          },
          { historyGroup }
        );
        if (result.ok) restored += 1;
        else refused.push({ entry, code: result.code, reason: result.reason });
      }
    } finally {
      historyGroup.end();
    }
  }

  return { restored, skipped: refused.length, refused };
}
