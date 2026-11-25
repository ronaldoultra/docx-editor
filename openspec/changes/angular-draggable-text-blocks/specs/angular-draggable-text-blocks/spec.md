# Spec Delta

## Purpose

Lets an external Angular host pass a list of reusable text blocks directly to `<docx-editor>` (or `<docx-editor-text-blocks>` in a composed editor), display them as draggable cards in a docked pane modeled on `<docx-editor-navigation>`, show invalid drop targets live during Angular CDK drag-drop, and insert dropped cards as floating OOXML text boxes or flow text.

## ADDED Requirements

### Requirement: Host-supplied text-blocks pane on `<docx-editor>` and `<docx-editor-text-blocks>`

`<docx-editor>` SHALL accept `[textBlocks]` and emit `(textBlockInsert)`, mirroring `[navigation]`. `<docx-editor-text-blocks>` SHALL display the host-supplied blocks as cards in a collapsible docked pane modeled on `<docx-editor-navigation>`.

#### Scenario: External host passes a list of form blocks directly to `<docx-editor>`

- **GIVEN** an external host passing `[textBlocks]="[{ id: 'b1', name: 'Dados do cliente', text: 'Nome: {{ person }}\nCPF: {{ cpf }}' }]"` to `<docx-editor>`
- **WHEN** the editor renders and the text-blocks pane opens
- **THEN** the pane displays a card titled `"Dados do cliente"`
- **AND** when the host updates the `textBlocks` input array with a second block, the pane displays both cards without recreating the engine

#### Scenario: Pane omits itself when `[textBlocks]` is absent or `false`

- **GIVEN** `<docx-editor [document]="bytes" />` without `[textBlocks]`
- **WHEN** the editor renders
- **THEN** no text-blocks pane or toggle button renders

#### Scenario: Composed host uses `<docx-editor-text-blocks>` inside `<docx-editor-viewport>`

- **GIVEN** `<docx-editor-viewport>` containing `<docx-editor-content />` and `<docx-editor-text-blocks [blocks]="blocks" [(open)]="open" />`
- **WHEN** the user clicks the pane toggle button
- **THEN** the pane opens and emits `openChange(true)`

#### Scenario: Host captures selected text to add to its own block list

- **GIVEN** `<docx-editor>` with selected text `"Cláusula padrão"`
- **WHEN** the external host calls `editorComponent.captureTextBlockFromSelection('Cláusula')`
- **THEN** it receives a `DocxTextBlock` with `name: 'Cláusula'` and `text: 'Cláusula padrão'`
- **AND** a collapsed selection returns `null`

### Requirement: Insert a text-block card as a floating text box or flow text

Clicking a card (or pressing Enter/Space) or calling `insertDocxTextBlock` SHALL insert a `'textbox'` block by running `insertTextBox` followed by `pasteWithoutFormatting` with `block.text`, and SHALL insert a `'flow'` block via `paste` (through the engine's sanitized HTML lane when `html` is provided).

#### Scenario: Click inserts a form block as a floating OOXML text box

- **GIVEN** an editable document with the caret in a body paragraph outside a table
- **WHEN** the user clicks a card with `{ id: 'b1', name: 'Formulário', text: 'Nome:\nData:' }`
- **THEN** the document gains a new floating text box anchored to that paragraph containing `"Nome:"` and `"Data:"`
- **AND** `(textBlockInsert)` emits `{ block, result: { ok: true } }`

#### Scenario: Flow block sanitizes untrusted HTML

- **GIVEN** an editable document with the caret in a body paragraph
- **WHEN** the host inserts a `'flow'` block whose `html` contains `<script>`, `onclick`, and a `javascript:` link alongside bold text
- **THEN** the bold text lands in the document
- **AND** no script, event handler, or `javascript:` link reaches the document

### Requirement: Angular CDK drag-drop with visible invalid drop-target feedback

Each card in `<docx-editor-text-blocks>` SHALL drag with Angular CDK drag-drop. During drag move, `evaluateTextBlockDropTarget` SHALL validate the pointer without moving the caret, and the UI SHALL visibly mark invalid drop targets.

#### Scenario: Dragging a text-box card over a table highlights the invalid table region

- **GIVEN** an editable document containing a table on page 1
- **WHEN** the user drags a `'textbox'` card over a painted `.docx-table-cell`
- **THEN** `evaluateTextBlockDropTarget` returns `{ valid: false, reason: 'insideTable', invalidRect }`
- **AND** the caret does not move
- **AND** the preview shows the localized invalid reason and the overlay outlines `invalidRect`

#### Scenario: Dragging outside the pages or in viewing/suggesting mode reports the refusal

- **GIVEN** coordinates outside every painted page
- **WHEN** `evaluateTextBlockDropTarget` runs
- **THEN** it returns `{ valid: false, reason: 'outsidePage' }`
- **GIVEN** an editor in viewing mode
- **WHEN** `evaluateTextBlockDropTarget` runs over a body paragraph
- **THEN** it returns `{ valid: false, reason: 'readOnly' }`
- **GIVEN** an editor in suggesting mode
- **WHEN** `evaluateTextBlockDropTarget` runs over a body paragraph for a `'textbox'` block
- **THEN** it returns `{ valid: false, reason: 'suggestingMode' }`

### Requirement: Drop at screen coordinates preserves document and selection on refusal

Releasing a dragged card (`cdkDragEnded`) SHALL call `insertDocxTextBlockAtPoint` with `event.dropPoint`, clear the invalid overlay, and emit `(textBlockInsert)`. When the drop point is invalid or refused by the engine, the document and previous selection SHALL remain unchanged.

#### Scenario: Dropping a card on a valid body paragraph inserts the text box there

- **GIVEN** an editable document with two body paragraphs
- **WHEN** the user drags a `'textbox'` card from `<docx-editor-text-blocks>` and releases it over the second paragraph
- **THEN** a floating text box containing the card's text is anchored to the second paragraph
- **AND** `(textBlockInsert)` emits with `result.ok === true` and the drop point

#### Scenario: Dropping a card over an invalid target changes nothing

- **GIVEN** an editable document with the caret in the first paragraph and a table in the second block
- **WHEN** the user releases a `'textbox'` card over the table or outside the pages
- **THEN** the document does not change
- **AND** the caret stays in the first paragraph
- **AND** the overlay clears and `(textBlockInsert)` emits with `result.ok === false`
