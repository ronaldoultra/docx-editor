# Proposal

## Why

Users add the same blocks of formatted text to many documents, such as a confidentiality clause or a signature block. Today they must copy these blocks from another file each time. The engine already lands formatted HTML through the `paste` command, so the Angular adapter can offer reusable blocks without engine work.

## What Changes

- Add a `DocxSnippet` type to `@docx-editor.dev/angular`: a predefined block with an `id`, a `name`, formatted `html`, and plain `text`.
- Add two functions to `@docx-editor.dev/angular`:
  - `insertDocxSnippet` inserts a snippet at the selection.
  - `insertDocxSnippetAtPoint` inserts a snippet at a screen point, for a drop.
- Both functions use only the public engine API: `positionAtPoint`, the `setSelection` command, and the `paste` command with `html`. The snippet HTML goes through the same sanitized paste lane as clipboard HTML.
- Add a "Blocos" panel to `examples/angular`. The panel lists two predefined snippets in Portuguese. The user clicks a snippet to insert it at the caret, or drags it onto a page with the Angular CDK drag-drop.
- The user cannot create, save, edit, or delete snippets. The host supplies the list.
- No change to `packages/core`. No new dependency for `@docx-editor.dev/angular`. The example adds `@angular/cdk`.

## Capabilities

### New Capabilities

- `angular-text-snippets`: Inserting host-supplied, predefined formatted text blocks into the document from Angular, by click or by drop at a screen point.

### Modified Capabilities

None.

## Impact

- **Code**: new `packages/angular/src/lib/snippets/`, new exports in `packages/angular/src/public-api.ts`, and a new panel in `examples/angular/src/app/`.
- **Public API**: new `@public` exports in `@docx-editor.dev/angular`. The API Extractor snapshot `docs/api/docx-editor-angular/index.api.md` changes.
- **Dependencies**: `@angular/cdk` (`~20.3.0`) in `examples/angular/package.json` only.
- **Tests**: Angular specs for the two functions, and a Playwright test in `examples/angular/e2e/` for the drag.
- **Parity**: this is new Angular behavior with no Vue counterpart. It does not go into `openspec/changes/angular-adapter-parity/parity-ledger.md`.
