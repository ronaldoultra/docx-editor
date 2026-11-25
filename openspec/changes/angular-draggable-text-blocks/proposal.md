# Proposal

## Why

External Angular applications (such as a main host app managing form templates) need to pass a list of reusable text blocks to `<docx-editor>` so users see those blocks as draggable cards inside the editor — in the same docked-pane style as `<docx-editor-navigation>` — and drag them directly onto a page to insert a floating OOXML text box.

Today `<docx-editor>` has no pane or input for host-supplied draggable text-block cards, no drop-target validation, and no visual indicator showing where a drop is invalid. Because `packages/core` already provides `insertTextBox`, `pasteWithoutFormatting`, `paste`, `positionAtPoint`, `setSelection`, `snapshot`, and `query({ type: 'selectedText' })`, the Angular adapter can ship `<docx-editor-text-blocks>` and wire it into `<docx-editor>` without changing any engine code in `packages/core`.

## What Changes

- Add a docked `<docx-editor-text-blocks>` pane component in `packages/angular/src/lib/text-blocks/`, modeled directly after `<docx-editor-navigation>`:
  - Accepts a host-supplied `[blocks]` list (`readonly DocxTextBlock[]`) and displays each entry as a card (name, optional category, optional description/preview, and kind badge).
  - Supports collapsible open/close state (`[toggle]`, `[defaultOpen]`, `[open]`, `(openChange)`), `[paneWidth]`, `[side]` (`'end' | 'start'`, defaulting to `'end'` so it does not collide with `<docx-editor-navigation>`), `[searchable]` filter, `[t]` label override, and optional custom card template (`ng-template[docxTextBlockCard]`).
  - Uses Angular CDK drag-drop (`@angular/cdk/drag-drop` — `cdkDropList`, `cdkDrag`, `cdkDragPreview`, `cdkDragMoved`, `cdkDragEnded`) so users drag any card onto a page or click/press Enter to insert it at the caret.
  - Evaluates the pointer target on `(cdkDragMoved)` with `evaluateTextBlockDropTarget` and visibly highlights invalid drop regions (`outsidePage`, `readOnly`, `suggestingMode`, `nonBodyStory`, `insideTable` with `invalidRect`) on both the drag preview and an accessible in-viewport overlay (`<docx-editor-text-block-drop-overlay>`).
- Wire `[textBlocks]` and `(textBlockInsert)` directly on `<docx-editor>` (`DocxEditorComponent`), mirroring `[navigation]`:
  - Passing `[textBlocks]="blocks()"` (array shorthand) or `[textBlocks]="options"` (`DocxEditorTextBlocksOptions`) renders `<docx-editor-text-blocks>` inside `<docx-editor-viewport>`.
  - Also exposes `insertTextBlock`, `insertTextBlockAtPoint`, and `captureTextBlockFromSelection` on `DocxEditorComponent`, plus pure helpers (`evaluateTextBlockDropTarget`, `insertDocxTextBlock`, `insertDocxTextBlockAtPoint`) for advanced hosts.
- Keep `packages/core` engine code untouched. Add only the required library UI i18n keys (`textBlocks.*`) to `packages/core/src/i18n/en.json` and mirror them across locales with `bun run i18n:fix` (plus Portuguese strings in `pt-BR.json`), following the repository i18n contract.
- Add `@angular/cdk` (`^19.0.0 || ^20.0.0`) as a `peerDependency` of `@docx-editor.dev/angular` (and `~20.2.0` devDependency / `examples/angular` dependency).
- Update `examples/angular` to show how an external host passes its own form blocks array into `<docx-editor [textBlocks]="..." (textBlockInsert)="..." />` (and into `<docx-editor-text-blocks>` in the composed variant).

## Capabilities

### New Capabilities

- `angular-draggable-text-blocks`: A docked `<docx-editor-text-blocks>` card pane (modeled on `<docx-editor-navigation>`) and `[textBlocks]` input on `<docx-editor>` that receive host-supplied blocks, drag them onto pages via Angular CDK drag-drop, display invalid drop zones live, and insert floating OOXML text boxes or flow text.

### Modified Capabilities

None.

## Impact

- **Code**: new `packages/angular/src/lib/text-blocks/`, new `[textBlocks]` input and `(textBlockInsert)` output/methods on `packages/angular/src/lib/docx-editor.component.ts`, new exports in `packages/angular/src/public-api.ts`, new `textBlocks.*` keys in `packages/core/src/i18n/` only (zero `packages/core` engine code edits), documentation in `packages/angular/README.md`, and host usage demo in `examples/angular/src/app/`.
- **Public API**: new `@public` exports and `DocxEditorComponent` members in `@docx-editor.dev/angular`. The API Extractor snapshot `docs/api/docx-editor-angular/index.api.md` changes.
- **Dependencies**: `@angular/cdk` added as `peerDependency` (`^19.0.0 || ^20.0.0`) and `devDependency` (`~20.2.0`) in `packages/angular/package.json`, and as `dependency` (`~20.2.0`) in `examples/angular/package.json`.
- **Tests**: Angular specs in `packages/angular/src/lib/text-blocks/text-blocks.spec.ts` and a Playwright test in `examples/angular/e2e/`.
