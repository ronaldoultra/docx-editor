# Proposal

## Why

After the user activates **Replace keywords** in the keywords pane, the placeholders leave the document and the pane shows each key as not found. The only way back is undo, and undo fails or removes other work when the user edited the document after the replacement. The user needs one button that switches the document between keys and values.

## What Changes

- The replace button of the keywords pane becomes a toggle. After a replacement, the same button reads **Restore keywords** and puts every original placeholder back where its value was written. The next click replaces the placeholders with the draft values again.
- The toggle works on all keys at once, as the replace button does today. It offers no restore for one row.
- Each toggle is one undo step.
- `replaceDocxKeywords` reports where it wrote each value, in a new `applied` field of its outcome.
- A new public function `restoreDocxKeywords` writes the original placeholder text back over each applied value. A value that the user changed after the replacement stays, and the outcome reports it as refused. Edits elsewhere in the paragraph do not block the restore.
- `injectDocxKeywords` exposes the applied record, a `mode` signal (`'keys'` or `'values'`), and a `restoreAll()` action. An undo that removes the values, or a new document, clears the record.
- In the values mode, each pane row shows how many placeholders it replaced, go-to selects the value text, and the highlight switch marks the value text.
- `<docx-editor-keywords>` gets a `restore` output, and `DocxEditorKeywordsOptions` gets an `onRestore` callback.
- New catalog keys in `en.json` and `pt-BR.json`: `keywords.restore`, `keywords.countReplaced`, `keywords.summary.restored`, and `keywords.summary.notRestored`.

## Capabilities

### New Capabilities

None.

### Modified Capabilities

- `angular-document-keywords`: `replaceDocxKeywords` reports applied values, a new restore requirement adds `restoreDocxKeywords`, and the reactive state adds the applied record, `mode`, and `restoreAll()`.
- `angular-keywords-pane`: the replace action becomes a toggle between keys and values, and the rows, go-to, and highlights follow the values mode.

## Impact

- Code: `packages/angular/src/lib/keywords/` (`keyword-replace.ts`, a new `keyword-restore.ts`, `keywords.ts`, `keywords-panel.component.ts`, `keywords-pane.component.ts`, `keywords-pane-options.ts`) and their specs.
- Catalogs: `packages/core/src/i18n/en.json` and `pt-BR.json`. No other `core` change.
- Public API: new type `DocxKeywordApplied`, new types `DocxKeywordRestoreOutcome` and `DocxKeywordRestoreRefusal`, new function `restoreDocxKeywords`, a new `applied` field on `DocxKeywordReplaceOutcome`, new members on `DocxKeywordsState`, and a new pane output. All additions; no breaking change. The Angular API snapshot changes.
- Example: `examples/angular/e2e/keywords.e2e.ts` covers the toggle.
