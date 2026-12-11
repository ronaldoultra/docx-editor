# Design

## Context

See `proposal.md` for the motivation. External Angular applications consume `<docx-editor>` and own a list of reusable form text blocks. Rather than forcing every consuming app to build its own drag-and-drop sidebar and drop-target validator from scratch, the host passes its list directly to `<docx-editor [textBlocks]="blocks()" />` (or mounts `<docx-editor-text-blocks [blocks]="blocks()" />` in a composed editor), following the same docked-pane pattern as `<docx-editor-navigation>`.

The adapter builds on these public engine APIs:

- `editor.positionAtPoint(clientX, clientY)` resolves client coordinates to an `EditorPointPosition` without moving the selection, or returns `null` outside editable pages.
- `editor.exec({ type: 'setSelection', range: { anchor, head } })` places the caret on the target paragraph.
- `editor.can({ type: 'insertTextBox' })` and `editor.exec({ type: 'insertTextBox' })` insert an anchored rectangular `<w:drawing>` text box at the selected body paragraph, switch the active scope to `{ kind: 'frame', ... }`, and focus the text box.
- `editor.exec({ type: 'pasteWithoutFormatting', text })` inserts plain or multiline (`\n`) text at the selection (or into the new text box) as one undo step, with the formatting of the target paragraph.
- `editor.exec({ type: 'paste', text, html })` inserts rich HTML at the selection (or into the new text box) through the same fidelity lane as a browser paste, as one undo step. The engine converts the HTML to a clipboard fragment and sanitizes it at that boundary. It refuses a fragment it cannot use as `{ ok: false, code: 'unsupported', reason }`, with `reason` `'unsupported-content'` or the chart reason, and returns `{ ok: true, changed: false }` when no lane takes the payload.
- `editor.query({ type: 'selectedText' })` supports capturing selected text for host block creation. No public query gives the selection as HTML.

Two changes go inside `packages/core`:

- `textBlocks.*` translation keys in `packages/core/src/i18n/en.json` (and `bun run i18n:fix` + Portuguese entries in `pt-BR.json`), because shipped library components must never hardcode user-facing English strings.
- The text box fit of decision 10: an optional `fit: 'text'` on `insertTextBox` and a new `fitTextBoxToText` command. Layout already supports `a:spAutoFit` and unwrapped text, so the fit adds no layout code.

## Goals / Non-Goals

**Goals:**

- Keep `packages/core` engine changes small: i18n catalog keys and the text box fit of decision 10.
- Give each text box from `'textbox'` mode the size of its text, as Word's **Resize shape to fit text**.
- Let any external Angular host pass a list of text blocks directly to `<docx-editor [textBlocks]="..." />` or `<docx-editor-text-blocks [blocks]="..." />`.
- Mirror `<docx-editor-navigation>`'s UX and API conventions: toggle button, controlled/uncontrolled `open`, configurable width, narrow-viewport overlay behavior, RTL/dark-mode support, `--doc-*` color tokens, and `[t]` label override.
- Use Angular CDK drag-drop (`@angular/cdk/drag-drop`) inside `<docx-editor-text-blocks>` for dragging cards onto pages, plus click/keyboard insertion for accessibility.
- Show invalid drop zones clearly in real time while dragging (both on `cdkDragPreview` and via an in-viewport highlight box over `invalidRect`).
- Demonstrate external-host consumption in `examples/angular` (both `<docx-editor>` and composed variants).

**Non-Goals:**

- Engine changes other than the text box fit of decision 10. The fit changes no layout or output code.
- A text box width that follows later typing. Only the height follows the text after the insertion, as in Word.
- An option to keep the fixed text box size in `'textbox'` mode.
- An Angular HTML sanitizer or HTML-to-OOXML converter. Block `html` goes to the engine `paste` lane unchanged, and the engine owns sanitization (see decision 8).
- A rich preview of `html` on the default card.
- Single-step undo for text box mode (`insertTextBox` + `pasteWithoutFormatting`).
- Persisting blocks inside `@docx-editor.dev/angular` (the external host owns its block data, API persistence, and create/edit/delete controls).

## Decisions

### 1. Component design modeled on `<docx-editor-navigation>`

`<docx-editor-text-blocks>` (`DocxEditorTextBlocksComponent`) mirrors [navigation.component.ts](file:///c:/Users/Ultra/Documents/GitHub/docx-editor/packages/angular/src/lib/navigation/navigation.component.ts):

- Placed inside `<docx-editor-viewport>` (automatically by `<docx-editor>` when `[textBlocks]` is active, or explicitly in a composed editor).
- Defaults to `side = 'end'` (inline-end edge, right in LTR and left in RTL) so it coexists cleanly with `<docx-editor-navigation>` on the inline-start edge.
- Renders a toggle button when closed (`toggle = true` by default) and a collapsible `<aside>` shell when open (`[attr.inert]="open() ? null : ''"`), with `role="region"` and localized `aria-label`.
- Supports controlled (`[open]` + `(openChange)`) and uncontrolled (`[defaultOpen]`) open state, matching `createNavigationPane`.
- Uses `injectScopeClassName()`, `injectChromeDir()`, and `injectFormControlLabel()` so color mode, RTL direction, and i18n labels match `<docx-editor-navigation>` automatically.
- Uses `--doc-*` tokens for all colors and surfaces (no hardcoded hex/rgba).
- Optional `<ng-template docxTextBlockCard let-block>` content projection lets an external host customize card visuals while keeping CDK drag-drop, click/keyboard insertion, and invalid-target feedback handled by `<docx-editor-text-blocks>`.

### 2. Data model and `<docx-editor>` input/output API

Exports in `packages/angular/src/lib/text-blocks/` (all tagged `@public`):

```ts
export interface DocxTextBlock {
  readonly id: string;
  readonly name: string;
  /**
   * Plain text of the block; `\n` creates paragraphs. It is inserted when `html` is absent,
   * goes with `html` as the plain clipboard flavor, and is the filter source.
   */
  readonly text: string;
  /**
   * Optional rich form of the block (bold, italic, underline, color, font, size, lists,
   * several paragraphs). Inserted through the engine `paste` lane, which sanitizes it.
   * Never rendered as HTML by the pane.
   */
  readonly html?: string;
  /** Optional short summary shown on the card instead of raw `text`. */
  readonly description?: string;
  /** Optional group label for filtering or grouping cards. */
  readonly category?: string;
}

export type DocxTextBlockInsertMode = 'text' | 'textbox';

export type DocxTextBlockDropReason =
  'outsidePage' | 'readOnly' | 'suggestingMode' | 'nonBodyStory' | 'insideTable';

export interface DocxTextBlockInvalidRect {
  readonly left: number;
  readonly top: number;
  readonly width: number;
  readonly height: number;
}

export type DocxTextBlockDropTarget =
  | {
      readonly valid: true;
      readonly position: EditorPointPosition;
    }
  | {
      readonly valid: false;
      readonly reason: DocxTextBlockDropReason;
      readonly invalidRect?: DocxTextBlockInvalidRect;
    };

export interface DocxTextBlockInsertResult {
  readonly ok: boolean;
  readonly reason?: string;
}

export interface DocxTextBlockInsertEvent {
  readonly block: DocxTextBlock;
  readonly result: DocxTextBlockInsertResult;
  readonly point?: Readonly<{ x: number; y: number }>;
}

/** Options for the text-blocks pane in `<docx-editor>`, mirroring `DocxEditorNavigationOptions`. */
export interface DocxEditorTextBlocksOptions {
  /** The host-supplied cards to display in the pane. */
  readonly blocks: readonly DocxTextBlock[];
  /** Custom pane title. Defaults to translated `textBlocks.title`. */
  readonly title?: string;
  /** Custom label translator. Falls back to the root translator and active catalog. */
  readonly t?: DocxEditorTranslate;
  /** Show the toggle button when closed. Defaults to `true`. */
  readonly toggle?: boolean;
  /** Show the search/filter input above the cards. Defaults to `true`. */
  readonly searchable?: boolean;
  /** Which edge of the viewport the pane docks to. Defaults to `'end'`. */
  readonly side?: 'start' | 'end';
  /** Width of the pane in px. Defaults to `300`. */
  readonly paneWidth?: number;
  /** Initial open state for an uncontrolled pane. Defaults to `false`. */
  readonly defaultOpen?: boolean;
  /** Controlled open state. */
  readonly open?: boolean;
  /** Receives `true` when the pane asks to open and `false` when it asks to close. */
  readonly onOpenChange?: (open: boolean) => void;
  /** Receives each completed or refused card insertion. */
  readonly onInsert?: (event: DocxTextBlockInsertEvent) => void;
}
```

On `DocxEditorComponent` (`<docx-editor>`), mirroring `[navigation]` (and keeping `docx-editor.component.ts` well under the 1000-line cap):

```ts
/**
 * Host-supplied draggable text blocks shown in a docked pane beside the pages.
 * Pass an array of `DocxTextBlock` for defaults, a `DocxEditorTextBlocksOptions` object for full
 * control, or `false`/`null` to hide the pane.
 */
readonly textBlocks: InputSignalWithTransform<
  DocxEditorTextBlocksOptions | null,
  readonly DocxTextBlock[] | DocxEditorTextBlocksOptions | false | null | undefined
>;

/** Emits after a text block is inserted or refused (from the pane or from component methods). */
readonly textBlockInsert: OutputEmitterRef<DocxTextBlockInsertEvent>;

/** Insert a text block at the current selection. */
insertTextBlock(block: DocxTextBlock): DocxTextBlockInsertResult;

/** Insert a text block at client coordinates `(clientX, clientY)`. */
insertTextBlockAtPoint(
  block: DocxTextBlock,
  clientX: number,
  clientY: number
): DocxTextBlockInsertResult;

/** Read the currently selected text as a `DocxTextBlock` draft for the host to store. */
captureTextBlockFromSelection(
  name: string,
  options?: Pick<DocxTextBlock, 'category' | 'description'>
): DocxTextBlock | null;
```

### 3. Angular CDK drag-drop and live invalid drop feedback

Inside `<docx-editor-text-blocks>`:

- Card container uses `cdkDropList` (`cdkDropListSortingDisabled`).
- Each card uses `cdkDrag` (`[cdkDragDisabled]="!canDrag()"`) with a `cdkDragPreview`:
  - Clicking the card (or pressing Enter/Space) inserts at the current selection via `insertDocxTextBlock`. Because CDK suppresses click after a drag past threshold, a drag never double-inserts.
  - `(cdkDragMoved)` runs `evaluateTextBlockDropTarget(editor, event.pointerPosition.x, event.pointerPosition.y, hostDocument)` throttled with `requestAnimationFrame` on the host window (`NgZone.runOutsideAngular`), updating a `dropTarget` signal only when validity, reason, or `invalidRect` changes.
  - While `dropTarget()?.valid === false`:
    1. The `cdkDragPreview` displays an invalid danger state and the translated reason (from `textBlocks.dropErrors.<reason>`).
    2. `<docx-editor-text-block-drop-overlay>` (rendered inside the pane/viewport with `pointer-events: none`, `contenteditable="false"`, `role="status"`, `aria-live="polite"`) outlines `invalidRect` (the hovered closed `[data-docx-hf]` band) with a dashed danger border and positions a status badge near the pointer so the user clearly sees **where** the drop is invalid.
  - `(cdkDragEnded)` clears the invalid overlay and calls `insertDocxTextBlockAtPoint(editor, block, event.dropPoint.x, event.dropPoint.y, hostDocument)`. On an invalid target, the document and selection stay unchanged and the CDK returns the card to the pane.

### 4. Target validation and insertion (`text-block-insert.ts`)

Pure functions also exported (`@public`) for standalone callers and unit tests:

- `evaluateTextBlockDropTarget(editor, clientX, clientY, hostDocument?, mode = 'text')`:
  1. `!editor.snapshot().editable` -> `{ valid: false, reason: 'readOnly' }`.
  2. In `'textbox'` mode: `editingMode === 'suggesting'` -> `suggestingMode`; a scope other than `body` or `frame` -> `nonBodyStory`.
  3. Resolves `const position = editor.positionAtPoint(clientX, clientY)` without moving selection. `null` -> `{ valid: false, reason: 'outsidePage', invalidRect? }`, with the rect of a closed `[data-docx-hf]` band found through `hostDocument.elementFromPoint` (via `injectEditorHostDocument()`, never global `document`).
  4. In `'textbox'` mode, a hit inside `.docx-table-fragment` or `.docx-table-cell` -> `{ valid: false, reason: 'insideTable', invalidRect }` with the table rect.
  5. Otherwise `{ valid: true, position }`. In `'text'` mode this includes table cells and suggesting mode.
- `insertDocxTextBlock(editor, block, mode = 'text')`:
  - `'text'`: refuses when `!editor.snapshot().editable`, inserts the block content (see below), and focuses the editor.
  - `'textbox'`: checks `editor.can({ type: 'insertTextBox' })`, runs `editor.exec({ type: 'insertTextBox' })`, and when the block has content, inserts it into the new text box. A block with content sends `fit: 'text'` and runs `fitTextBoxToText` after the content (decision 10).
  - Block content: when `block.html` is a non-empty string, `editor.exec({ type: 'paste', text: block.text, html: block.html })`; otherwise `editor.exec({ type: 'pasteWithoutFormatting', text: block.text })`. A refused `paste` returns `{ ok: false, reason }` with the engine reason.
- `insertDocxTextBlockAtPoint(editor, block, clientX, clientY, hostDocument?, mode = 'text')`:
  - Runs `evaluateTextBlockDropTarget`. When invalid, returns `{ ok: false, reason: target.reason }` without touching selection or document.
  - Saves `editor.getSelectionRange()`, moves selection to `target.position`, runs `insertDocxTextBlock`, and restores the previous selection if the engine refuses.

### 5. Minimal `packages/core/src/i18n` keys

Add a `textBlocks` section to `packages/core/src/i18n/en.json`, mirror it with `bun run i18n:fix`, and translate `packages/core/src/i18n/pt-BR.json`:

- `textBlocks.title` ("Text blocks" / "Blocos de texto")
- `textBlocks.ariaLabel` ("Text blocks pane" / "Painel de blocos de texto")
- `textBlocks.openPane` / `textBlocks.closePane`
- `textBlocks.filterPlaceholder` ("Filter blocks…" / "Filtrar blocos…")
- `textBlocks.empty` ("No text blocks available" / "Nenhum bloco de texto disponível")
- `textBlocks.noMatches` ("No matching blocks" / "Nenhum bloco encontrado")
- `textBlocks.insertHint` ("Drag onto a page or click to insert" / "Arraste para a página ou clique para inserir")
- `textBlocks.insertMode.label`, `textBlocks.insertMode.text`, `textBlocks.insertMode.textbox` ("Insert as" / "Inserir como", "Text only" / "Apenas texto", "Text box" / "Caixa de texto")
- `textBlocks.dropErrors.outsidePage`, `textBlocks.dropErrors.readOnly`, `textBlocks.dropErrors.suggestingMode`, `textBlocks.dropErrors.nonBodyStory`, `textBlocks.dropErrors.insideTable`

### 6. External-host demonstration in `examples/angular`

`examples/angular/src/app/app.component.ts` acts as the consuming host application:

- Holds a `blocks = signal<readonly DocxTextBlock[]>(...)` signal preloaded with realistic form cards (for example `"Dados do solicitante"`, `"Endereço"`, and `"Assinatura e data"`), plus a compact host form to add a new block or capture the current selection via `editor.captureTextBlockFromSelection(...)`.
- Passes `[textBlocks]="{ blocks: blocks(), defaultOpen: true }"` directly to `<docx-editor>` and handles `(textBlockInsert)` to show status feedback. The user picks plain text or text box with the switch inside the pane.
- Also mounts `<docx-editor-text-blocks [blocks]="blocks()" />` in `examples/angular/src/app/composed/composed-editor.component.ts` to demonstrate the composition API.

### 7. Insertion mode switch inside the pane

The pane owns an **Insert as** switch (`role="radiogroup"`, two `role="radio"` buttons) with `DocxTextBlockInsertMode` values `'text'` and `'textbox'`. The mode belongs to the pane, not to each block, so the same host blocks work in both modes. An earlier draft had a per-block `kind` and a rich `'flow'` HTML lane; both are removed. Decision 8 brings rich text back as an optional `html` field. It keeps its formatting in `'text'` mode and arrives as plain text in `'textbox'` mode.

- `'text'` (default) inserts at the exact engine position under the drop point, in one undo step, and needs no table, story, or suggesting-mode refusal.
- `'textbox'` keeps the earlier floating text box. `insertTextBox` with `at` places the box at the drop point: its left edge at the pointer, its top at the top of the nearest line, and the whole box on the page. It needs two undo steps for the box and the text (five with the fit of decision 10 and the style of decision 9) and the `suggestingMode`, `nonBodyStory`, and `insideTable` refusals.
- The pane follows the `open` pattern: `insertMode` (controlled), `defaultInsertMode` (uncontrolled), `insertModeChange`, plus `insertModeToggle` to hide the switch. `DocxEditorTextBlocksOptions` mirrors them as `insertMode`, `defaultInsertMode`, `onInsertModeChange`, and `insertModeToggle`.
- `DocxTextBlockInsertEvent.mode` reports the mode of each insertion. `insertTextBlock` and `insertTextBlockAtPoint` on `<docx-editor>` take the mode as an optional last argument (`'text'` by default).

### 8. Rich-text blocks through the engine paste lane

A block can carry an optional `html` field with its formatting: bold, italic, underline, color, font, size, lists, and several paragraphs. The adapter does not convert or clean the HTML. It hands `html` to the engine `paste` command, the same lane as a browser paste, so a block keeps the same fidelity and the same sanitization as pasted content.

- `text` stays required. It goes with `html` as the plain clipboard flavor, it is the only content when `html` is absent or empty, and it is the filter source. The host keeps `text` close to the visible text of `html`.
- In `'text'` mode the `paste` command is one undo step, as `pasteWithoutFormatting` is. In `'textbox'` mode the paste runs inside the new text box, after `insertTextBox`, so the box and the text stay two undo steps.
- The engine opens its rich paste lane only in the body story (`storyScope().kind === 'body'` in `surface-clipboard-ops.ts`). Inside the new text box the scope is `frame`, so `paste` degrades to the plain flavor: the paragraphs of `text` arrive without run formatting. This change adds no engine code, so it records the limit. A later engine change can open the rich lane in a text box, with no adapter change.
- A `paste` refusal (`unsupported-content`, or the chart reason) refuses the insertion. `insertDocxTextBlockAtPoint` then restores the previous selection, as for any engine refusal. In `'textbox'` mode a refusal after `insertTextBox` leaves the empty text box; the result reports the refusal, and the host can undo the box. Task 5.2 adds a `textBlocks.dropErrors.*` key only if a new reason needs a label.
- A `paste` that changes nothing (`{ ok: true, changed: false }`) is not a refusal. When `html` is present and gives no content, the adapter falls back to `pasteWithoutFormatting` with `text`, so a block never inserts nothing without a reason.
- `captureTextBlockFromSelection` keeps plain-text capture. No public engine contract gives the selection as HTML, and this change adds no engine code. The README documents that limit. If a public contract appears, capture fills `html` from it.
- The default card shows `description` or `text`, never `html`. A custom `docxTextBlockCard` template receives the block; the README tells hosts not to bind `html` to `[innerHTML]`.

### 9. Text box style through the engine shape commands

A text box from `'textbox'` mode can take a fill and an outline. The style uses the public `setShapeFill` and `setShapeOutline` commands, so the adapter adds no engine code and writes the same XML as the shape pane.

- `DocxTextBlockBoxStyle` has `fill?: { visible?, color?, transparency? }` and `outline?: { visible?, color?, widthPt?, dash? }`. The values are those of `SetShapeFillCommand` and `SetShapeOutlineCommand`: `color` is `RRGGBB`, `#RRGGBB`, or a theme color (`ShapeColorValue`).
- `DocxTextBlock.boxStyle` sets the style of one block. The `textBoxStyle` input of `<docx-editor-text-blocks>` sets the pane default, and `DocxEditorTextBlocksOptions.textBoxStyle` mirrors it. The adapter merges them field by field: each field of the block style is over the same field of the pane default. `insertDocxTextBlock` and `insertDocxTextBlockAtPoint` take the pane default as an optional last argument.
- The two commands act on the selected drawing only. After `insertTextBox` and the text, the scope is the `frame` of the new box, and `getActiveScope()` gives its `drawingNodeId`. The adapter selects the box with `selectMatch` and a zero-length range in that `frame` scope; the engine then selects the drawing that hosts the frame, as for a search hit in a text box. Each command carries `drawingNodeId`, so a different selection refuses it. Then `setSelection` with the caret that the box had before opens the box again, so typing continues in the box.
- The adapter always sends both commands, so `'textbox'` mode is five undo steps: the box, the text, the fit of decision 10, the fill, and the outline. `exec` does not accept a history group for these commands, so the TSDoc of `insertDocxTextBlock` records the extra steps.
- The adapter checks each value before the command: a color must be `RRGGBB`, `#RRGGBB`, or a known theme slot with a `shift` from -100 to 100; `transparency` runs from 0 to 1; `widthPt` runs from 0.25 to 1584; `dash` is a known preset. A value that is not valid is skipped. A section with no valid value sends `visible: false`. `visible: false` sends only `visible: false`, because the engine refuses a hidden fill with a color. A command that the engine refuses is skipped too. The style never refuses the insertion of the text.
- The box starts transparent and without an outline: a section that is absent, or has no valid value, hides that part. In a section that sets a value, a field left out keeps the engine default (a white fill, a 1 pt black outline).
- `'text'` mode ignores the style.
- Optional pane controls (`textBoxStyleControls`, `false` by default) show in text box mode: a fill switch with a color, and an outline switch with a color and a width. They edit the pane default, which starts from `textBoxStyle` through a `linkedSignal`, and report each change with `textBoxStyleChange` (`onTextBoxStyleChange` in the options). A switch that is off removes its section. The width is clamped to the range of `setShapeOutline`. The labels are `textBlocks.boxStyle.*` keys.

### 10. Text box sized to its text

In `'textbox'` mode a box with content fits its text, as Word's **Resize shape to fit text**. There is no option. Before this decision, the box had the fixed engine size: `min(300 pt, column width)` wide and `TEXTBOX_HEIGHT_POINTS` (90 pt) high, with `<a:noAutofit/>`. A long block clipped, and a short block left empty space.

The size rules:

- **Width at insertion**: the longest line of the box text without wrapping, plus the left and right insets. The maximum is half the width of the page under the box (`page.box.width / 2`, from `w:pgSz/@w:w` of its section). A longer line wraps at that maximum. For several paragraphs, the widest paragraph sets the width.
- **Height**: the box keeps `a:spAutoFit`. Layout already gives such a box the height of its text (`fitHeightToText` in `packages/core/src/layout/textbox-story-layout.ts`), so the height follows each edit.
- **Width after insertion**: fixed. Typing never changes the width. A line that passes the right edge wraps, and the box grows down. The fit does not use `wrap="none"`: Word never wraps such a box, so a long line paints past the page edge.
- **Saved size**: the fit writes the fitted size to `wp:extent` and `a:ext`, so Word and other readers open the box at that size.

Engine additions in `packages/core`:

- `insertTextBox` takes an optional `fit?: 'text'`. With it, `buildTextboxDrawing` writes `<a:spAutoFit/>` in place of `<a:noAutofit/>`, and the starting width is half the page width. Without it, the command does not change, so the toolbar text box keeps its fixed size.
- A new `fitTextBoxToText` command with an optional `drawingNodeId`. Without it, the command acts on the text box of the active `frame` scope. It:
  1. Lays out the story at an unbounded measure, as the `noWrap` path of `layoutTextboxStory` does, and takes the widest line.
  2. Caps the content width at half the page width less the insets (the same cap as `maxUnwrappedBoxWidthPt`), lays out again at that width, and reads the fitted height.
  3. Writes `{ cx, cy }` with the `resizeDrawing` op without `textFit: 'release'`, so `a:spAutoFit` stays.
  4. Moves the box back onto the page with `positionDrawing` when the new size passes a page edge. Today `pagePositionOf` clamps with the fixed 90 pt height, so a tall box can pass the bottom edge.
- `fitTextBoxToText` is one undo step and keeps the caret in the box. `can()` refuses it outside a text box, in a viewing editor, and in suggesting mode. An empty story keeps its size and returns `{ ok: true, changed: false }`.
- The new command and the new field are public API of `@docx-editor.dev/core`.

The adapter:

- `insertBlock` sends `{ type: 'insertTextBox', at?, fit: 'text' }` for a block with content. A block without content sends no `fit` and keeps the default size.
- After the content, it runs `fitTextBoxToText`, then the style of decision 9. The undo steps are, in order: the box, the text, the fit, the fill, and the outline.
- It skips a fit refusal, as it skips a style refusal. The text stays, and the box keeps its starting size. When the content insertion fails, the adapter runs no fit.

### Security and host-realm controls

- Never read global `document` or `window`; resolve them via `injectEditorHostDocument()` and `hostWindowOf(element)` so pop-out windows and iframes work and `no-restricted-globals` passes.
- Never use `innerHTML` or HTML string templates for card titles, descriptions, previews, or drop badges.
- Block `html` is attacker-controlled host data. It enters the document only through the engine `paste` lane, which parses it into a clipboard fragment and sanitizes it at that boundary: no script, no `on*` handler, links through `sanitizeHref`, and no remote fetch. The Angular layer never writes `html` into the DOM: no `innerHTML`, no `[innerHTML]` binding, and no `DomSanitizer` bypass.
- Without `html`, `text` enters through `pasteWithoutFormatting` in both modes, so markup in `text` stays escaped literal text.
- `@angular/cdk` is a `peerDependency` of `@docx-editor.dev/angular` so the host app supplies one shared copy.

## Risks / Trade-offs

- [Adding `@angular/cdk` as a peer dependency of `@docx-editor.dev/angular`] -> Required for `<docx-editor-text-blocks>` to use Angular CDK drag-drop directly inside the shipped component. External Angular apps using CDK share one copy without duplication.
- [Adding i18n keys to `packages/core/src/i18n/`] -> Strictly JSON catalog strings, required so shipped Angular components comply with the repository i18n policy and `bun run i18n:validate`.
- [Engine code for the text box fit] -> The change is no longer adapter-only. The fit adds one command and one optional field, reuses the existing `resizeDrawing` and `positionDrawing` ops, and adds no layout code. `core` has no unit tests, so the Angular specs and the e2e test cover the fit.
- [The saved extent after later typing] -> The fit writes the size at insertion. Later typing changes the laid-out height, not `cy`. Word computes `a:spAutoFit` again when it opens the file, so Word shows the right height. A reader that ignores `a:spAutoFit` can show the older height.
- [Half the page width as the maximum] -> In a narrow column, the box can be wider than the column. The box floats with `wp:wrapNone` and stays on the page, so it does not break the layout.
