# Spec Delta

## MODIFIED Requirements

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

### Requirement: Reactive Angular state and highlights

`injectDocxKeywords` SHALL expose reactive Angular signals for detected matches, unique keys, editability, the values that its last replace applied and that the document still holds, an action that selects one of those values, and a mode that reads `values` while that list is not empty and `keys` otherwise. It SHALL run engine work outside `NgZone`, optionally highlight detected placeholders, or the applied values in the `values` mode, through `injectHighlights`, and clean up its highlight set on destroy.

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

## ADDED Requirements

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
