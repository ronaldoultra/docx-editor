# angular-document-keywords Specification

## Purpose

Lets an Angular host discover, highlight, insert, and replace template keyword placeholders such as `{{ person }}` in an open DOCX document without modifying `packages/core`.

## Requirements

### Requirement: Keyword placeholder format and discovery

The adapter SHALL scan every story returned by `editor.getParagraphs()` and extract keyword placeholders delimited by `open` and `close` (default `{{` and `}}`), trimming surrounding whitespace around the key name. Discovery SHALL work across XML run boundaries, tables, headers, footers, footnotes, endnotes, and supported text boxes.

#### Scenario: Whitespace variants match the same key

- **GIVEN** a document containing `{{ person }}` in the first paragraph and `{{person}}` in the second paragraph
- **WHEN** the host calls `findDocxKeywords(editor)`
- **THEN** the result lists two matches in document order, both with `key: 'person'`
- **AND** each match carries its exact `raw` text and non-empty `ranges`

#### Scenario: Placeholder split across XML runs

- **GIVEN** a paragraph whose OOXML splits `{{ `, `person`, and ` }}` across three separate `<w:r>` runs
- **WHEN** the host calls `findDocxKeywords(editor)`
- **THEN** the result contains one match with `key: 'person'` covering the full placeholder

#### Scenario: Placeholders across non-body stories

- **GIVEN** a document with `{{ person }}` in a body table cell, a header, a footer, a footnote, and a text box
- **WHEN** the host calls `findDocxKeywords(editor)`
- **THEN** all five occurrences appear in the returned matches

### Requirement: Replace keywords in one undo step

`replaceDocxKeywords` SHALL replace every matched placeholder whose key exists in `values` in a single pass, preserve the run formatting of the first character of each replaced placeholder, leave omitted keys untouched, and group all writes into one undo step. The outcome SHALL report, for each replaced placeholder, its key, its original placeholder text, the value written, and the location of the value in the document after the replacement.

#### Scenario: Replace all occurrences of a keyword

- **GIVEN** a document containing `{{ person }}` in two paragraphs and a header, with the first occurrence formatted in bold
- **WHEN** the host calls `replaceDocxKeywords(editor, { person: 'JOÃO' })`
- **THEN** all three occurrences read `JOÃO`
- **AND** the first `JOÃO` keeps bold formatting
- **AND** the outcome reports `replaced: 3`, `skipped: 0`, and empty `missingKeys`
- **AND** one `undo` command restores all three `{{ person }}` placeholders

#### Scenario: Single-pass replacement prevents chained substitution

- **GIVEN** a document containing `{{ a }}` and `{{ b }}`
- **WHEN** the host calls `replaceDocxKeywords(editor, { a: '{{ b }}', b: 'JOÃO' })`
- **THEN** the first placeholder becomes `{{ b }}` and the second becomes `JOÃO`

#### Scenario: Omitted keys stay untouched

- **GIVEN** a document containing `{{ person }}` and `{{ city }}`
- **WHEN** the host calls `replaceDocxKeywords(editor, { person: 'JOÃO' })`
- **THEN** `{{ person }}` becomes `JOÃO` and `{{ city }}` stays unchanged
- **AND** `missingKeys` contains `['city']`

#### Scenario: Applied values report their new location

- **GIVEN** a paragraph that reads `{{ a }} and {{ b }}`
- **WHEN** the host calls `replaceDocxKeywords(editor, { a: 'JOÃO SILVA', b: 'X' })`
- **THEN** the outcome holds two applied entries in document order
- **AND** each entry locates exactly its value text in the paragraph that now reads `JOÃO SILVA and X`
- **AND** each entry carries the original placeholder text, `{{ a }}` and `{{ b }}`

#### Scenario: Refused placeholders are not applied

- **GIVEN** a document with `{{ person }}` in locked content and `{{ person }}` in the body
- **WHEN** the host calls `replaceDocxKeywords(editor, { person: 'JOÃO' })`
- **THEN** the outcome holds one applied entry, for the body placeholder only

### Requirement: Editing mode and protection rules

Keyword replacement SHALL respect the editor's active editing mode, document protection, and content-control locks.

#### Scenario: Suggesting mode records tracked replacements

- **GIVEN** an editor in suggesting mode with an author and a document containing `{{ person }}`
- **WHEN** the host calls `replaceDocxKeywords(editor, { person: 'JOÃO' })`
- **THEN** the replacement lands as a tracked deletion of `{{ person }}` and a tracked insertion of `JOÃO` by that author

#### Scenario: Viewing mode refuses without changing the document

- **GIVEN** an editor in viewing mode and a document containing `{{ person }}`
- **WHEN** the host calls `replaceDocxKeywords(editor, { person: 'JOÃO' })`
- **THEN** the document does not change
- **AND** the outcome reports `replaced: 0` and records the refusal

#### Scenario: Locked content control skips without blocking unlocked matches

- **GIVEN** a document with one `{{ person }}` inside a locked content control and another `{{ person }}` in a normal paragraph
- **WHEN** the host calls `replaceDocxKeywords(editor, { person: 'JOÃO' })`
- **THEN** the normal paragraph reads `JOÃO` and the locked control keeps `{{ person }}`
- **AND** the outcome reports `replaced: 1` and `skipped: 1`

### Requirement: Insert a keyword placeholder at the selection

`insertDocxKeyword` SHALL insert a delimited placeholder at the current selection using the caret's formatting and return `false` without changing the document when the editor is not editable or the key is invalid.

#### Scenario: Insert placeholder at caret

- **GIVEN** an editable document with the caret inside a paragraph
- **WHEN** the host calls `insertDocxKeyword(editor, 'person')`
- **THEN** the paragraph receives `{{ person }}` at the caret
- **AND** the function returns `true`

#### Scenario: Viewing mode refuses insertion

- **GIVEN** an editor in viewing mode
- **WHEN** the host calls `insertDocxKeyword(editor, 'person')`
- **THEN** the document does not change
- **AND** the function returns `false`

### Requirement: Untrusted input and validation

Keyword scanning and value lookup SHALL treat document text as attacker-controlled input: scanning SHALL run in linear time without catastrophic backtracking, lookups on plain objects SHALL use own properties only, and replacement values containing paragraph marks or U+FFFC SHALL be refused.

#### Scenario: Prototype property names in the document are ignored

- **GIVEN** a document containing `{{ __proto__ }}`, `{{ constructor }}`, and `{{ toString }}`
- **WHEN** the host calls `replaceDocxKeywords(editor, { person: 'JOÃO' })`
- **THEN** none of the three placeholders change
- **AND** all three keys appear in `missingKeys`

#### Scenario: Replacement value with a line break is refused

- **GIVEN** a document containing `{{ person }}`
- **WHEN** the host calls `replaceDocxKeywords(editor, { person: 'JOÃO\nSILVA' })`
- **THEN** the document does not change
- **AND** the outcome reports `replaced: 0`, `skipped: 1`, and a refusal with `code: 'invalidArgs'`

### Requirement: Reactive Angular state and highlights

`injectDocxKeywords` SHALL expose reactive Angular signals for detected matches, unique keys, editability, the applied values that the document still holds, an action that selects one applied value, and a mode that reads `values` while applied values exist and `keys` otherwise. It SHALL run engine work outside `NgZone`, optionally highlight detected placeholders, or the applied values in the `values` mode, through `injectHighlights`, and clean up its highlight set on destroy.

#### Scenario: Signals update after document edits and highlight cleanup runs on destroy

- **GIVEN** a component under `docxEditorRoot` calling `injectDocxKeywords(() => ({ highlight: true }))`
- **WHEN** the document contains `{{ person }}`
- **THEN** `keys()` equals `['person']` and `matches().length` equals `1`
- **WHEN** the component replaces `person` with `JOÃO`
- **THEN** `keys()` becomes `[]` and `matches()` becomes `[]`
- **WHEN** Angular destroys the component
- **THEN** the highlight set is cleared

#### Scenario: Mode follows replace and restore

- **GIVEN** a component under `docxEditorRoot` calling `injectDocxKeywords()` and a document that contains `{{ person }}`
- **WHEN** the component calls `replaceAll({ person: 'JOÃO' })`
- **THEN** `mode()` reads `values` and the applied record holds one entry
- **WHEN** the component calls `restoreAll()`
- **THEN** `mode()` reads `keys`, the applied record is empty, and `keys()` equals `['person']`

#### Scenario: Undo clears the values mode

- **GIVEN** a component in the `values` mode after `replaceAll({ person: 'JOÃO' })`
- **WHEN** the user runs undo and `{{ person }}` returns
- **THEN** `mode()` reads `keys` and the applied record is empty

#### Scenario: A new document clears the values mode

- **GIVEN** a component in the `values` mode
- **WHEN** the editor opens another document
- **THEN** `mode()` reads `keys` and the applied record is empty

#### Scenario: Highlights mark the values in the values mode

- **GIVEN** a component calling `injectDocxKeywords(() => ({ highlight: true }))` in the `values` mode after replacing `{{ person }}` with `JOÃO`
- **WHEN** the highlights render
- **THEN** the highlight set covers the text `JOÃO`

### Requirement: Restore replaced keywords in one undo step

`restoreDocxKeywords` SHALL write the original placeholder text back over each applied value from a replace outcome, in one undo step. It SHALL restore a value at its current position after edits elsewhere in the document or in the same paragraph. It SHALL refuse, and leave in place, a value whose text the user changed.

#### Scenario: Round trip keeps the document text

- **GIVEN** a document with `{{ person }}` twice and `{{ city }}` once
- **WHEN** the host replaces with `{ person: 'JOÃO', city: 'RIO' }` and then calls `restoreDocxKeywords` with the applied entries
- **THEN** the document text equals the text before the replacement
- **AND** the outcome reports `restored: 3` and `skipped: 0`
- **AND** one `undo` command brings back `JOÃO`, `JOÃO`, and `RIO`

#### Scenario: Original placeholder spelling returns

- **GIVEN** a document with `{{Person}}` and the option `caseSensitive: false`
- **WHEN** the host replaces with `{ person: 'JOÃO' }` and then restores
- **THEN** the document reads `{{Person}}`, not `{{ person }}`

#### Scenario: Edit before the value in the same paragraph

- **GIVEN** a paragraph that read `Dear {{ person }}` and now reads `Dear JOÃO` after a replacement
- **WHEN** the user types `Hello. ` at the start of the paragraph and the host restores
- **THEN** the paragraph reads `Hello. Dear {{ person }}`

#### Scenario: Changed value stays

- **GIVEN** two `{{ person }}` placeholders replaced with `JOÃO`
- **WHEN** the user changes the first `JOÃO` to `JOSÉ` and the host restores
- **THEN** the first value stays `JOSÉ` and the second becomes `{{ person }}`
- **AND** the outcome reports `restored: 1`, `skipped: 1`, and one refusal for the changed value

#### Scenario: Read-only editor refuses the restore

- **GIVEN** applied entries from a replacement and an editor in viewing mode
- **WHEN** the host calls `restoreDocxKeywords`
- **THEN** the document does not change and every entry is refused with the code `readOnly`

#### Scenario: Restore in suggesting mode

- **GIVEN** a replacement made in suggesting mode
- **WHEN** the host restores in suggesting mode
- **THEN** the accepted text of the document equals the text before the replacement and the restore records tracked changes
