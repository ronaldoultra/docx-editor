# Proposal

## Why

Users build contract and letter templates with keyword placeholders such as `{{ person }}` and replace them with concrete values such as `JOÃO`. Today an Angular host must scan paragraphs, track XML run splits, manage undo groups, and handle story boundaries by hand. The engine already exposes `getParagraphs`, `acceptedTextRanges`, `beginHistoryGroup`, `replaceMatch`, `replaceAcceptedText`, `pasteWithoutFormatting`, and `setHighlights`, so the Angular adapter can provide document keyword workflows without engine changes.

## What Changes

- Add typed keyword helpers to `@docx-editor.dev/angular`:
  - `findDocxKeywords` scans every story in the open document for keyword placeholders such as `{{ person }}` or `{{person}}`.
  - `replaceDocxKeywords` replaces every matched keyword present in a caller-supplied map with its replacement value in one undo step, preserving run formatting.
  - `insertDocxKeyword` inserts a formatted placeholder such as `{{ person }}` at the current selection.
- Add `injectDocxKeywords` to `@docx-editor.dev/angular` for composition hosts: reactive `matches`, `keys`, and `canReplace` signals, optional live highlighting through `injectHighlights`, and zone-safe actions (`replaceAll`, `replaceOne`, `insert`, `select`, `refresh`).
- Use only the public engine API. Do not change `packages/core` and do not add dependencies to `@docx-editor.dev/angular`.
- Add a "Palavras-chave" panel to `examples/angular` that detects placeholders in the open document, lets the user enter values such as `JOÃO` for `person`, highlights placeholders on the pages, inserts sample keywords, and replaces all occurrences in one undo step.
- Keep example-only Portuguese text inside `examples/angular/`. Do not add keys to `packages/core/src/i18n/`.

## Capabilities

### New Capabilities

- `angular-document-keywords`: Discovering, highlighting, inserting, and replacing template keyword placeholders (such as `{{ person }}` -> `JOÃO`) in an open DOCX document from Angular.

### Modified Capabilities

None.

## Impact

- **Code**: new `packages/angular/src/lib/keywords/`, new exports in `packages/angular/src/public-api.ts`, documentation in `packages/angular/README.md`, and a new panel in `examples/angular/src/app/keywords/`.
- **Public API**: new `@public` exports in `@docx-editor.dev/angular`. The API Extractor snapshot `docs/api/docx-editor-angular/index.api.md` changes.
- **Dependencies**: none.
- **Tests**: Angular specs in `packages/angular/src/lib/keywords/keywords.spec.ts` and a Playwright test in `examples/angular/e2e/`.
