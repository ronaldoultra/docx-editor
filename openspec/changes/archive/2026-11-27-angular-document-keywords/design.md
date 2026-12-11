# Design

## Context

See `proposal.md` for the motivation. This change must not modify `packages/core`. The public engine API already supplies every capability needed for document keyword placeholders:

- `editor.getParagraphs()` returns `ParagraphText` entries across body paragraphs, tables, nested tables, content controls, headers, footers, footnotes, endnotes, and supported text boxes, including pages that are not yet painted. Because `acceptedText` concatenates XML runs and removes tracked deletions, a placeholder split across multiple `<w:r>` runs by Word still reads as one continuous string (`{{ person }}`).
- `acceptedTextRanges(paragraph, from, to)` from `@docx-editor.dev/core/editor` converts an `acceptedText` match into model `HighlightRange` entries with `expectedText`, ready for `setHighlights()`, `injectHighlights()`, and `selectMatch()`.
- `editor.beginHistoryGroup()` merges multiple synchronous writes into one undo step across paragraphs and stories. Both `replaceMatch` and `replaceAcceptedText` support `{ historyGroup }`.
- `editor.exec({ type: 'replaceMatch', match, text }, { historyGroup })` replaces a single contiguous model range atomically without opening closed stories (headers, footers, notes) and preserves the run formatting of the first replaced character through right-biased insertion.
- `editor.exec({ type: 'replaceAcceptedText', match, text }, { historyGroup })` replaces an `acceptedText` range across all stories, including text boxes (`frame`) and ranges split by a tracked deletion.
- `editor.exec({ type: 'pasteWithoutFormatting', text })` inserts a plain placeholder string at the current selection with the caret's formatting.

## Goals / Non-Goals

**Goals:**

- Provide framework-light imperative functions (`findDocxKeywords`, `replaceDocxKeywords`, `insertDocxKeyword`) that work with both `<docx-editor>` (`getEditor()`) and `docxEditorRoot`.
- Provide a reactive signal primitive (`injectDocxKeywords`) that matches `injectDocumentSearch`, `injectDocumentOutline`, and `injectHighlights`.
- Replace all matching keywords in a single pass and one undo step without breaking run formatting or causing chained substitution.
- Demonstrate the full workflow in `examples/angular` with a Portuguese "Palavras-chave" panel.

**Non-Goals:**

- Adding a packaged keyword UI panel component to `@docx-editor.dev/angular` (library UI strings belong in `packages/core/src/i18n/en.json`, and this change does not touch `packages/core`).
- Template logic such as conditionals, loops, expressions, or nested placeholders (`{{ {{ a }} }}`).
- Multiline paragraph splitting when a replacement value contains line breaks.
- Converting placeholders into Word `MERGEFIELD` fields or OOXML content controls.
- Persisting keyword lists or values in the adapter.

## Decisions

### Single-pass scan on `acceptedText` instead of repeated `replaceAllMatches`

`replaceAllMatches` searches one literal query string at a time. Calling it in a loop over a value map has three drawbacks:

1. Exact string queries miss whitespace variants (`{{person}}` versus `{{ person }}`).
2. `replaceAllMatches` cannot discover which keywords exist in the document before the user supplies values.
3. Sequential calls can cause chained substitution when one replacement value contains another placeholder (for example `{ a: '{{ b }}', b: 'JOÃO' }` would turn `{{ a }}` into `JOÃO`).

Instead, `findDocxKeywords` scans `editor.getParagraphs()` once and extracts matches from each paragraph's `acceptedText`. `replaceDocxKeywords` iterates those matches back-to-front within each paragraph so earlier offsets never shift and replacement text is never re-scanned.

### Per-match write strategy (`replaceMatch` with `replaceAcceptedText` fallback)

- When `acceptedTextRanges()` returns exactly one contiguous model span (`ranges.length === 1`), call `replaceMatch` with that range. `replaceMatch` replaces the entire placeholder token atomically without prefix/suffix grapheme diffing, so tracked replacements in suggesting mode always strike the full placeholder and insert the full value.
- When `replaceMatch` returns `code: 'unsupported'` (for example, inside a text box) or when a tracked deletion splits the placeholder into multiple spans (`ranges.length > 1`), call `replaceAcceptedText` on the `acceptedText` range with `expectedText: match.raw`.
- Wrap all replacements in one `editor.beginHistoryGroup()` and call `group.end()` in a `finally` block so one undo restores every replaced keyword across all stories.

### Library API surface

`packages/angular/src/lib/keywords/keyword-replace.ts` exports (all tagged `@public`):

```ts
export interface DocxKeywordOptions {
  readonly open?: string;
  readonly close?: string;
  readonly caseSensitive?: boolean;
}

export interface DocxKeywordMatch {
  readonly key: string;
  readonly raw: string;
  readonly blockId: string;
  readonly start: number;
  readonly length: number;
  readonly ranges: readonly HighlightRange[];
}

export interface DocxKeywordRefusal {
  readonly match: DocxKeywordMatch;
  readonly code: string;
  readonly reason: string;
}

export interface DocxKeywordReplaceOutcome {
  readonly replaced: number;
  readonly skipped: number;
  readonly missingKeys: readonly string[];
  readonly refused: readonly DocxKeywordRefusal[];
}

export type DocxKeywordValues = Readonly<Record<string, string>> | ReadonlyMap<string, string>;

export function findDocxKeywords(
  editor: DocxEditorInstance,
  options?: DocxKeywordOptions
): readonly DocxKeywordMatch[];

export function replaceDocxKeywords(
  editor: DocxEditorInstance,
  values: DocxKeywordValues,
  options?: DocxKeywordOptions
): DocxKeywordReplaceOutcome;

export function insertDocxKeyword(
  editor: DocxEditorInstance,
  key: string,
  options?: DocxKeywordOptions
): boolean;
```

Key behavior details:

- Default delimiters are `open = '{{'` and `close = '}}'`. Empty delimiters throw `RangeError`.
- Whitespace inside delimiters is trimmed to produce `key`, so `{{ person }}` and `{{person}}` both yield `key: 'person'`.
- Default `caseSensitive` is `true`. When `caseSensitive` is `false`, key lookups normalize with `.toLowerCase()`.
- Keys present in the document but absent from `values` remain untouched and are listed once in `missingKeys` in first-seen order.
- In viewing mode (`!editor.snapshot().editable`), `replaceDocxKeywords` does not mutate the document, skips every matched occurrence that has a value, and reports the refusal.
- `insertDocxKeyword` builds `${open} ${trimmedKey} ${close}`, refuses empty keys or keys containing delimiters or line breaks, calls `pasteWithoutFormatting`, focuses the editor, and returns `true` only when `result.ok && result.changed !== false`.

`packages/angular/src/lib/keywords/keywords.ts` exports (all tagged `@public`):

```ts
export interface DocxKeywordsInjectOptions extends DocxKeywordOptions {
  readonly highlight?: boolean;
  readonly highlightName?: string;
  readonly highlightOptions?: HighlightOptions;
}

export interface DocxKeywordsState {
  readonly matches: Signal<readonly DocxKeywordMatch[]>;
  readonly keys: Signal<readonly string[]>;
  readonly canReplace: Signal<boolean>;
  readonly replaceAll: (values: DocxKeywordValues) => DocxKeywordReplaceOutcome;
  readonly replaceOne: (match: DocxKeywordMatch, value: string) => boolean;
  readonly insert: (key: string) => boolean;
  readonly select: (match: DocxKeywordMatch) => boolean;
  readonly refresh: () => void;
}

export function injectDocxKeywords(options?: () => DocxKeywordsInjectOptions): DocxKeywordsState;
```

- `injectDocxKeywords` reads `injectDocxEditor()` and subscribes to `change` events (running engine reads and commands inside `NgZone.runOutsideAngular` and updating signals inside `NgZone.run`).
- When `highlight` is `true`, it delegates page highlights to `injectHighlights`, which automatically clears the highlight set on destroy.

### Security controls for untrusted DOCX content

- **Linear-time scan**: Find tokens with an iterative `indexOf(open)` / `indexOf(close)` loop over `paragraph.acceptedText` and validate that the trimmed inner text contains no whitespace, no `open` delimiter, and no `\uFFFC` object sentinel. This avoids regex backtracking completely regardless of custom delimiters or attacker-crafted text.
- **Prototype-pollution guard**: Resolve plain object values with `Object.hasOwn(values, key)` (or `Map.has`/`Map.get` for `ReadonlyMap`). A document containing `{{ __proto__ }}`, `{{ constructor }}`, or `{{ toString }}` never reads inherited properties from `Object.prototype`.
- **Paragraph mark and object sentinel validation**: Values containing `/[\r\n\v\f\u2028\u2029\uFFFC]/` are refused before calling `exec` and recorded in `refused` with `code: 'invalidArgs'`.
- **No HTML sinks**: All placeholder keys and replacement values stay plain text.

### Example app panel

`examples/angular/src/app/keywords/keywords-panel.component.ts` provides a standalone `OnPush` "Palavras-chave" panel mounted beside the editor in `examples/angular/src/app/app.component.ts`:

- Displays every keyword detected in the active document with its occurrence count and a text input for its value (for example `person` -> `JOÃO`).
- Offers quick-insert buttons for sample placeholders (`person`, `company`, `date`).
- Lets the user highlight detected placeholders on the pages and jump to individual matches.
- Runs `replaceDocxKeywords` when the user clicks **Substituir palavras-chave** and displays the summary counts.
- Keeps all Portuguese strings strictly in `examples/angular/src/app/keywords/`.

## Risks / Trade-offs

- [Replacement value with line breaks is refused] -> Both `replaceMatch` and `replaceAcceptedText` reject paragraph marks by design. Refusing them keeps the behavior predictable and avoids corrupting run or paragraph boundaries. Multiline insertion can be added later as a separate opt-in mode.
- [Many placeholders in a very large document] -> Each `replaceMatch` / `replaceAcceptedText` call commits under one `historyGroup`. For typical business templates (tens to low hundreds of placeholders), synchronous grouped commits stay fast and keep exact per-match refusal reporting. If a future workload needs thousands of replacements in one pass, a batch engine command can be evaluated separately.
- [Placeholder inside a Word field result] -> `acceptedText` represents an atomic field as `\uFFFC`, which the scanner rejects as a keyword boundary, so fields are never partially overwritten.
- [Placeholder split by a tracked deletion or inside a text box] -> Handled by falling back to `replaceAcceptedText`, which uses grapheme diffing only on those fallback matches.
