# Design

## Context

See `proposal.md` for the motivation. External Angular applications consume `<docx-editor>` and own a list of reusable form text blocks. Rather than forcing every consuming app to build its own drag-and-drop sidebar and drop-target validator from scratch, the host passes its list directly to `<docx-editor [textBlocks]="blocks()" />` (or mounts `<docx-editor-text-blocks [blocks]="blocks()" />` in a composed editor), following the same docked-pane pattern as `<docx-editor-navigation>`.

Engine work in `packages/core` stays at zero:

- `editor.positionAtPoint(clientX, clientY)` resolves client coordinates to an `EditorPointPosition` without moving the selection, or returns `null` outside editable pages.
- `editor.exec({ type: 'setSelection', range: { anchor, head } })` places the caret on the target paragraph.
- `editor.can({ type: 'insertTextBox' })` and `editor.exec({ type: 'insertTextBox' })` insert an anchored rectangular `<w:drawing>` text box at the selected body paragraph, switch the active scope to `{ kind: 'frame', ... }`, and focus the text box.
- `editor.exec({ type: 'pasteWithoutFormatting', text })` fills the new text box with plain or multiline (`\n`) text.
- `editor.exec({ type: 'paste', text, html })` inserts rich or plain content into body flow through the bounded paste sanitizer when `kind` is `'flow'`.
- `editor.query({ type: 'selectedText' })` supports capturing selected text for host block creation.

The only touch inside `packages/core` is adding `textBlocks.*` translation keys to `packages/core/src/i18n/en.json` (and running `bun run i18n:fix` + Portuguese entries in `pt-BR.json`) because shipped library components must never hardcode user-facing English strings.

## Goals / Non-Goals

**Goals:**

- Keep `packages/core` engine code untouched (i18n catalog keys only).
- Let any external Angular host pass a list of text blocks directly to `<docx-editor [textBlocks]="..." />` or `<docx-editor-text-blocks [blocks]="..." />`.
- Mirror `<docx-editor-navigation>`'s UX and API conventions: toggle button, controlled/uncontrolled `open`, configurable width, narrow-viewport overlay behavior, RTL/dark-mode support, `--doc-*` color tokens, and `[t]` label override.
- Use Angular CDK drag-drop (`@angular/cdk/drag-drop`) inside `<docx-editor-text-blocks>` for dragging cards onto pages, plus click/keyboard insertion for accessibility.
- Show invalid drop zones clearly in real time while dragging (both on `cdkDragPreview` and via an in-viewport highlight box over `invalidRect`).
- Demonstrate external-host consumption in `examples/angular` (both `<docx-editor>` and composed variants).

**Non-Goals:**

- Modifying `packages/core` store, layout, output, contracts, or editor commands.
- Single-step undo for `insertTextBox` + `pasteWithoutFormatting` (deferred unless `insertTextBox` later accepts an optional `text` field in `packages/core`).
- Persisting blocks inside `@docx-editor.dev/angular` (the external host owns its block data, API persistence, and create/edit/delete controls).
- Custom floating text-box width, height, or border styling beyond what `insertTextBox` produces.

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
export type DocxTextBlockKind = 'textbox' | 'flow';

export interface DocxTextBlock {
  readonly id: string;
  readonly name: string;
  /** Plain text inserted into the text box (or flow); `\n` creates paragraphs. */
  readonly text: string;
  /** Optional short summary shown on the card instead of raw `text`. */
  readonly description?: string;
  /** Optional rich HTML used only when `kind` is `'flow'`. */
  readonly html?: string;
  /** Insertion mode. Defaults to `'textbox'`. */
  readonly kind?: DocxTextBlockKind;
  /** Optional group label for filtering or grouping cards. */
  readonly category?: string;
}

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
  /** Width of the pane in px. Defaults to `260`. */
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
  options?: Pick<DocxTextBlock, 'kind' | 'category' | 'description'>
): DocxTextBlock | null;
```

### 3. Angular CDK drag-drop and live invalid drop feedback

Inside `<docx-editor-text-blocks>`:

- Card container uses `cdkDropList` (`cdkDropListSortingDisabled`).
- Each card uses `cdkDrag` (`[cdkDragDisabled]="!canDrag()"`) with a `cdkDragPreview`:
  - Clicking the card (or pressing Enter/Space) inserts at the current selection via `insertDocxTextBlock`. Because CDK suppresses click after a drag past threshold, a drag never double-inserts.
  - `(cdkDragMoved)` runs `evaluateTextBlockDropTarget(editor, block, event.pointerPosition.x, event.pointerPosition.y, hostDocument)` throttled with `requestAnimationFrame` on the host window (`NgZone.runOutsideAngular`), updating a `dropTarget` signal only when validity, reason, or `invalidRect` changes.
  - While `dropTarget()?.valid === false`:
    1. The `cdkDragPreview` displays an invalid danger state and the translated reason (from `textBlocks.dropErrors.<reason>`).
    2. `<docx-editor-text-block-drop-overlay>` (rendered inside the pane/viewport with `pointer-events: none`, `contenteditable="false"`, `role="status"`, `aria-live="polite"`) outlines `invalidRect` (for example the hovered `.docx-table-fragment` or `[data-docx-hf]` band) with a dashed danger border and positions a status badge near the pointer so the user clearly sees **where** the drop is invalid.
  - `(cdkDragEnded)` clears the invalid overlay and calls `insertDocxTextBlockAtPoint(editor, block, event.dropPoint.x, event.dropPoint.y, hostDocument)`. On an invalid target, the document and selection stay unchanged and the CDK returns the card to the pane.

### 4. Target validation and insertion (`text-block-insert.ts`)

Pure functions also exported (`@public`) for standalone callers and unit tests:

- `evaluateTextBlockDropTarget(editor, block, clientX, clientY, hostDocument?)`:
  1. Checks `editor.snapshot()`:
     - `!snapshot.editable` -> `{ valid: false, reason: 'readOnly' }`.
     - `kind === 'textbox'` and `snapshot.editingMode === 'suggesting'` -> `{ valid: false, reason: 'suggestingMode' }`.
     - `kind === 'textbox'` and `snapshot.scope.kind !== 'body' && snapshot.scope.kind !== 'frame'` -> `{ valid: false, reason: 'nonBodyStory' }`.
  2. Resolves `const position = editor.positionAtPoint(clientX, clientY)` without moving selection:
     - `null` -> `{ valid: false, reason: 'outsidePage', invalidRect? }` (captures `[data-docx-hf]` rect when hovering closed header/footer furniture).
  3. When `kind === 'textbox'` and `hostDocument` is available (via `injectEditorHostDocument()`, never global `document`):
     - Checks `hostDocument.elementFromPoint(clientX, clientY)`.
     - If inside `.docx-table-fragment` or `.docx-table-cell`, returns `{ valid: false, reason: 'insideTable', invalidRect }` with the table bounding rect.
  4. Otherwise returns `{ valid: true, position }`.
- `insertDocxTextBlock(editor, block)`:
  - For `'textbox'` (default): checks `editor.can({ type: 'insertTextBox' })`, runs `editor.exec({ type: 'insertTextBox' })`, and when `block.text.length > 0`, runs `editor.exec({ type: 'pasteWithoutFormatting', text: block.text })`.
  - For `'flow'`: refuses when `!editor.snapshot().editable`, runs `editor.exec({ type: 'paste', text: block.text, ...(block.html ? { html: block.html } : {}) })`, and focuses the editor.
- `insertDocxTextBlockAtPoint(editor, block, clientX, clientY, hostDocument?)`:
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
- `textBlocks.kind.textbox` / `textBlocks.kind.flow`
- `textBlocks.dropErrors.outsidePage`, `textBlocks.dropErrors.readOnly`, `textBlocks.dropErrors.suggestingMode`, `textBlocks.dropErrors.nonBodyStory`, `textBlocks.dropErrors.insideTable`

### 6. External-host demonstration in `examples/angular`

`examples/angular/src/app/app.component.ts` acts as the consuming host application:

- Holds a `blocks = signal<readonly DocxTextBlock[]>(...)` signal preloaded with realistic form cards (for example `"Dados do solicitante"`, `"Endereço"`, and `"Assinatura e data"`), plus a compact host form to add a new block or capture the current selection via `editor.captureTextBlockFromSelection(...)`.
- Passes `[textBlocks]="{ blocks: blocks(), defaultOpen: true }"` directly to `<docx-editor>` and handles `(textBlockInsert)` to show status feedback.
- Also mounts `<docx-editor-text-blocks [blocks]="blocks()" />` in `examples/angular/src/app/composed/composed-editor.component.ts` to demonstrate the composition API.

### Security and host-realm controls

- Never read global `document` or `window`; resolve them via `injectEditorHostDocument()` and `hostWindowOf(element)` so pop-out windows and iframes work and `no-restricted-globals` passes.
- Never use `innerHTML` or HTML string templates for card titles, descriptions, previews, or drop badges.
- Optional `html` on `'flow'` blocks passes strictly through the engine's sanitized `paste` command.
- `@angular/cdk` is a `peerDependency` of `@docx-editor.dev/angular` so the host app supplies one shared copy.

## Risks / Trade-offs

- [Adding `@angular/cdk` as a peer dependency of `@docx-editor.dev/angular`] -> Required for `<docx-editor-text-blocks>` to use Angular CDK drag-drop directly inside the shipped component. External Angular apps using CDK share one copy without duplication.
- [Two undo steps for text-box blocks without touching `packages/core` engine code] -> `insertTextBox` and `pasteWithoutFormatting` commit one undo step each. Keeps `packages/core` engine code completely untouched; can upgrade later to a single undo step if `insertTextBox` adds an optional `text` field in `packages/core`.
- [Table detection during drag uses painted `.docx-table-fragment` / `.docx-table-cell` classes] -> Only used for live invalid-zone visual feedback during `cdkDragMoved`; final admission is always enforced by `editor.can({ type: 'insertTextBox' })` on drop, restoring the previous selection on refusal.
- [Adding i18n keys to `packages/core/src/i18n/`] -> Strictly JSON catalog strings (zero engine TypeScript changes), required so shipped Angular components comply with the repository i18n policy and `bun run i18n:validate`.
