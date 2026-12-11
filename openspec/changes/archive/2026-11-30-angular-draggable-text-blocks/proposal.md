# Proposal

## Why

External Angular applications (such as a main host app managing form templates) need to pass a list of reusable text blocks to `<docx-editor>` so users see those blocks as draggable cards inside the editor — in the same docked-pane style as `<docx-editor-navigation>` — and drag them directly onto a page to insert the block at the drop point, as plain text or as a floating OOXML text box.

Form templates often need formatted text: a bold label, an italic note, a colored warning, a bulleted list, or several paragraphs. A host must be able to supply that formatting with the block, not only plain text.

Today `<docx-editor>` has no pane or input for host-supplied draggable text-block cards, no drop-target validation, and no visual indicator showing where a drop is invalid. Because `packages/core` already provides `insertTextBox`, `paste` (with an optional sanitized `html` payload), `pasteWithoutFormatting`, `positionAtPoint`, `setSelection`, `snapshot`, and `query({ type: 'selectedText' })`, the Angular adapter can ship `<docx-editor-text-blocks>` and wire it into `<docx-editor>` with one small engine addition: a text box that fits its text.

The engine text box has a fixed size: up to 300 pt wide and 90 pt high. A long block clips, and a short block leaves empty space. A block in a text box must take the size of its text.

## What Changes

- Add a docked `<docx-editor-text-blocks>` pane component in `packages/angular/src/lib/text-blocks/`, modeled directly after `<docx-editor-navigation>`:
  - Accepts a host-supplied `[blocks]` list (`readonly DocxTextBlock[]`) and displays each entry as a card (name, optional category, optional description/preview).
  - Supports collapsible open/close state (`[toggle]`, `[defaultOpen]`, `[open]`, `(openChange)`), `[paneWidth]`, `[side]` (`'end' | 'start'`, defaulting to `'end'` so it does not collide with `<docx-editor-navigation>`), `[searchable]` filter, `[t]` label override, and optional custom card template (`ng-template[docxTextBlockCard]`).
  - Uses Angular CDK drag-drop (`@angular/cdk/drag-drop` — `cdkDropList`, `cdkDrag`, `cdkDragPreview`, `cdkDragMoved`, `cdkDragEnded`) so users drag any card onto a page or click/press Enter to insert it at the caret.
  - Evaluates the pointer target on `(cdkDragMoved)` with `evaluateTextBlockDropTarget` and visibly marks invalid drop targets (`outsidePage`, `readOnly`, and in text box mode `suggestingMode`, `nonBodyStory`, and `insideTable`, with an `invalidRect` outline over a closed header or footer band or a table) on both the drag preview and an accessible in-viewport overlay (`<docx-editor-text-block-drop-overlay>`). In text mode any editable text position is valid, a table cell included.
- Add an **Insert as** switch inside the pane (`DocxTextBlockInsertMode`): `'text'` (default) inserts the block at the drop point, as one undo step; `'textbox'` inserts a floating text box with `insertTextBox` and fills it with the block.
- Add an optional `html` field to `DocxTextBlock` for rich-text blocks: bold, italic, underline, color, font, size, lists, and several paragraphs. When `html` is present, both modes insert with `exec({ type: 'paste', text, html })`, the engine rich clipboard lane, which sanitizes the HTML at the paste boundary. The engine opens that lane only in the body story, so in `'textbox'` mode the block arrives as its plain `text`. When `html` is absent, both modes insert `text` with `pasteWithoutFormatting`, and each `\n` starts a new paragraph. `text` stays required: it is the plain fallback and the filter source, and the default card shows `text` or `description`, never rendered `html`. An engine clipboard refusal (`unsupported-content`, `chart-content`) refuses the insertion and restores the selection.
- Add a text box style (`DocxTextBlockBoxStyle`): a `fill` (color, transparency, `visible`) and an `outline` (color, `widthPt`, `dash`, `visible`), with the same values as the engine `setShapeFill` and `setShapeOutline` commands. A block sets it in `boxStyle`, and the pane sets a default in a `textBoxStyle` input, mirrored in `DocxEditorTextBlocksOptions`. Each field of the block style is over the same field of the pane default. In `'textbox'` mode the adapter applies the style to the new text box after the text. Without a style, the box is transparent and has no outline. A value that is not valid is skipped and never refuses the text. `'text'` mode ignores the style.
- Fit each text box to its text in `'textbox'` mode, with no option, as Word's **Resize shape to fit text**. The width is the longest unwrapped line of the text plus the insets, up to half the page width. The box keeps `a:spAutoFit`, so the height follows the text. After the insertion, the width stays fixed while the user types, and only the height follows the text. The saved extent holds the fitted size. This needs two engine additions in `packages/core`: an optional `fit: 'text'` on `insertTextBox` and a new `fitTextBoxToText` command. A block without content keeps the default size. A fit refusal never refuses the text.
- Wire `[textBlocks]` and `(textBlockInsert)` directly on `<docx-editor>` (`DocxEditorComponent`), mirroring `[navigation]`:
  - Passing `[textBlocks]="blocks()"` (array shorthand) or `[textBlocks]="options"` (`DocxEditorTextBlocksOptions`) renders `<docx-editor-text-blocks>` inside `<docx-editor-viewport>`.
  - Also exposes `insertTextBlock`, `insertTextBlockAtPoint`, and `captureTextBlockFromSelection` on `DocxEditorComponent`, plus pure helpers (`evaluateTextBlockDropTarget`, `insertDocxTextBlock`, `insertDocxTextBlockAtPoint`) for advanced hosts.
- Keep all other `packages/core` engine code untouched. Add the required library UI i18n keys (`textBlocks.*`) to `packages/core/src/i18n/en.json` and mirror them across locales with `bun run i18n:fix` (plus Portuguese strings in `pt-BR.json`), following the repository i18n contract.
- Add `@angular/cdk` (`^19.0.0 || ^20.0.0`) as a `peerDependency` of `@docx-editor.dev/angular` (and `~20.2.0` devDependency / `examples/angular` dependency).
- Update `examples/angular` to show how an external host passes its own form blocks array into `<docx-editor [textBlocks]="..." (textBlockInsert)="..." />` (and into `<docx-editor-text-blocks>` in the composed variant).

## Capabilities

### New Capabilities

- `angular-draggable-text-blocks`: A docked `<docx-editor-text-blocks>` card pane (modeled on `<docx-editor-navigation>`) and `[textBlocks]` input on `<docx-editor>` that receive host-supplied blocks, drag them onto pages via Angular CDK drag-drop, display invalid drop zones live, and insert a dropped card as text or as a floating OOXML text box, as the pane switch picks, with the formatting of an optional `html` field or as plain text, with an optional fill and outline on the text box, and with the text box sized to its text.

### Modified Capabilities

None.

## Impact

- **Code**: new `packages/angular/src/lib/text-blocks/`, new `[textBlocks]` input and `(textBlockInsert)` output/methods on `packages/angular/src/lib/docx-editor.component.ts`, new exports in `packages/angular/src/public-api.ts`, new `textBlocks.*` keys in `packages/core/src/i18n/`, the text box fit in `packages/core/src/contracts/editor.ts`, `packages/core/src/store/package/textbox-drawing-builder.ts`, and `packages/core/src/editor/` (no layout code), documentation in `packages/angular/README.md`, and host usage demo in `examples/angular/src/app/`.
- **Public API**: new `@public` exports and `DocxEditorComponent` members in `@docx-editor.dev/angular`. The API Extractor snapshot `docs/api/docx-editor-angular/index.api.md` changes. `@docx-editor.dev/core` gains the `fitTextBoxToText` command and the `fit` field of `insertTextBox`, so its API snapshot changes too.
- **Dependencies**: `@angular/cdk` added as `peerDependency` (`^19.0.0 || ^20.0.0`) and `devDependency` (`~20.2.0`) in `packages/angular/package.json`, and as `dependency` (`~20.2.0`) in `examples/angular/package.json`.
- **Tests**: Angular specs in `packages/angular/src/lib/text-blocks/text-blocks.spec.ts` and a Playwright test in `examples/angular/e2e/`.
