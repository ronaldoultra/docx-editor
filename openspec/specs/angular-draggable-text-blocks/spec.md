# angular-draggable-text-blocks Specification

## Purpose

Lets an external Angular host pass a list of reusable text blocks directly to `<docx-editor>` (or `<docx-editor-text-blocks>` in a composed editor), display them as draggable cards in a docked pane modeled on `<docx-editor-navigation>`, show invalid drop targets live during Angular CDK drag-drop, and insert a dropped card at the drop point as text or as a floating text box, as the user picks in the pane, with the formatting of an optional `html` field or as plain text.

## Requirements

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

### Requirement: Pane switch between plain text and text box insertion

`<docx-editor-text-blocks>` SHALL show an **Insert as** switch (`role="radiogroup"`) with the `DocxTextBlockInsertMode` values `'text'` (default) and `'textbox'`, in controlled (`[insertMode]`) or uncontrolled (`[defaultInsertMode]`) state. Each `DocxTextBlockInsertEvent` SHALL carry the `mode` used.

#### Scenario: The user switches the pane to text box mode

- **GIVEN** an open uncontrolled text-blocks pane
- **WHEN** the user clicks **Text box** in the switch
- **THEN** the **Text box** option has `aria-checked="true"` and the pane emits `insertModeChange('textbox')`
- **AND** the next card insertion uses `'textbox'` and emits it in `mode`

#### Scenario: A controlled pane only emits the pick

- **GIVEN** a pane with `[insertMode]="'text'"`
- **WHEN** the user clicks **Text box**
- **THEN** the pane emits `insertModeChange('textbox')` and the **Text only** option stays checked

#### Scenario: The host hides the switch or sets the mode through `<docx-editor>`

- **GIVEN** `<docx-editor [textBlocks]="{ blocks, insertModeToggle: false, defaultInsertMode: 'textbox' }" />`
- **WHEN** the pane renders
- **THEN** no **Insert as** switch renders
- **AND** a card insertion uses `'textbox'`

### Requirement: Insert a text-block card as plain text or as a text box

Clicking a card (or pressing Enter/Space) or calling `insertDocxTextBlock` SHALL insert the block in the active mode. `'text'` SHALL insert the block at the selection as one undo step. `'textbox'` SHALL run `insertTextBox`, then insert the block into the new text box. For a block without `html`, both modes SHALL insert only `block.text` with `pasteWithoutFormatting`, with the formatting of the target paragraph, each `\n` SHALL start a new paragraph, and no HTML SHALL enter the document.

#### Scenario: Text mode inserts a form block as plain text at the caret

- **GIVEN** an editable document with the caret in a body paragraph and the pane in `'text'` mode
- **WHEN** the user clicks a card with `{ id: 'b1', name: 'Formulário', text: 'Nome:\nData:' }`
- **THEN** `"Nome:"` lands at the caret and `"Data:"` starts a new paragraph
- **AND** the document gains no `<w:drawing>` or text box
- **AND** `(textBlockInsert)` emits `{ block, mode: 'text', result: { ok: true } }`

#### Scenario: Text box mode inserts a form block as a floating OOXML text box

- **GIVEN** an editable document with the caret in a body paragraph outside a table and the pane in `'textbox'` mode
- **WHEN** the user clicks the same card
- **THEN** the document gains a new floating text box anchored to that paragraph containing `"Nome:"` and `"Data:"`
- **AND** the body text of the paragraph does not change
- **AND** `(textBlockInsert)` emits `{ block, mode: 'textbox', result: { ok: true } }`

#### Scenario: Markup in the block text stays literal

- **GIVEN** an editable document with the caret in a body paragraph
- **WHEN** the host inserts a block without `html` whose `text` is `<b>x</b><script>alert(1)</script>`
- **THEN** the document holds those characters as escaped literal text
- **AND** no bold run, script, or element reaches the document

#### Scenario: A viewing editor refuses the insertion

- **GIVEN** an editor in viewing mode
- **WHEN** the host calls `insertTextBlock`
- **THEN** the result is `{ ok: false, reason: 'readOnly' }` and the document does not change

### Requirement: Rich-text blocks through the engine paste lane

`DocxTextBlock` SHALL accept an optional `html` field with the block formatting. When `html` is a non-empty string, both modes SHALL insert with `exec({ type: 'paste', text: block.text, html: block.html })`, and `'text'` mode SHALL stay one undo step. In `'textbox'` mode the engine SHALL degrade the paste to the plain flavor. When `html` is absent or empty, or the paste changes nothing, the block SHALL insert `text` with `pasteWithoutFormatting`. `text` SHALL stay required.

#### Scenario: Text mode inserts a formatted block at the caret

- **GIVEN** an editable document with the caret in a body paragraph and the pane in `'text'` mode
- **WHEN** the user clicks a card with `text: 'Nome: \nObservação'` and `html: '<p><b>Nome:</b> <span style="color:#C00000">obrigatório</span></p><p><i>Observação</i></p>'`
- **THEN** the document gains a bold run `"Nome:"`, a red run `"obrigatório"`, and a new paragraph with an italic run `"Observação"`
- **AND** one undo removes the whole insertion
- **AND** `(textBlockInsert)` emits `{ block, mode: 'text', result: { ok: true } }`

#### Scenario: Text box mode puts the plain flavor of a formatted block in the new text box

- **GIVEN** an editable document with the caret in a body paragraph outside a table and the pane in `'textbox'` mode
- **WHEN** the user clicks the same card
- **THEN** the new floating text box holds `"Nome: obrigatório"` and `"Observação"` in two paragraphs, without run formatting, because the engine opens its rich paste lane only in the body story
- **AND** the body text of the anchor paragraph does not change

#### Scenario: A formatted list block keeps its list

- **GIVEN** an editable document with the caret in a body paragraph
- **WHEN** the host inserts a block with `html: '<ul><li>Item 1</li><li>Item 2</li></ul>'`
- **THEN** the document gains two list paragraphs `"Item 1"` and `"Item 2"`

#### Scenario: A block without `html` uses the plain text

- **GIVEN** an editable document with the caret in a body paragraph
- **WHEN** the host inserts a block with `text: 'Nome:'` and no `html`
- **THEN** the engine runs `pasteWithoutFormatting` with `'Nome:'`
- **AND** the inserted run has the formatting of the target paragraph

#### Scenario: Selection capture keeps plain text

- **GIVEN** `<docx-editor>` with a bold selected run `"Cláusula padrão"`
- **WHEN** the external host calls `editorComponent.captureTextBlockFromSelection('Cláusula')`
- **THEN** it receives a `DocxTextBlock` with `text: 'Cláusula padrão'`
- **AND** the block has no `html` while the engine gives no public HTML form of the selection

### Requirement: Text box style for text box insertion

`DocxTextBlock` SHALL accept an optional `boxStyle` (`DocxTextBlockBoxStyle`: a `fill` and an `outline` with the values of `setShapeFill` and `setShapeOutline`). `<docx-editor-text-blocks>` SHALL accept a `textBoxStyle` pane default, mirrored in `DocxEditorTextBlocksOptions`. Each block field SHALL be over the same pane field. In `'textbox'` mode the adapter SHALL style the new box after the text and put the caret back in the box. `'text'` mode SHALL ignore the style.

#### Scenario: The pane default styles a new text box

- **GIVEN** `<docx-editor>` with `textBlocks` options that set `textBoxStyle: { fill: { color: 'FFF2CC' }, outline: { color: '#1F3864', widthPt: 2, dash: 'dash' } }`
- **WHEN** the host inserts a block in `'textbox'` mode
- **THEN** the new text box has a solid fill `FFF2CC` and a 2 pt dashed outline `1F3864`
- **AND** the scope is the `frame` of the new box, so typing continues in the box

#### Scenario: The block style is over the pane default

- **GIVEN** the same pane default
- **WHEN** the host inserts a block with `boxStyle: { fill: { color: { theme: 'accent1', shift: 40 } }, outline: { widthPt: 4 } }` in `'textbox'` mode
- **THEN** the box has the fill of the block, a 4 pt outline, and the outline color and dash of the pane default

#### Scenario: No style gives a transparent box without an outline

- **GIVEN** no `textBoxStyle` and a block without `boxStyle`
- **WHEN** the host inserts the block in `'textbox'` mode
- **THEN** the box has no fill and no outline
- **AND** five undo steps remove the outline, the fill, the fitted size, the text, and the box

#### Scenario: A fill without an outline

- **GIVEN** a block with `boxStyle: { fill: { color: 'E2EFDA', transparency: 0.5 } }`
- **WHEN** the host inserts the block in `'textbox'` mode
- **THEN** the box has a half-transparent fill `E2EFDA` and no outline
- **AND** one undo gives the outline back and keeps the fill and the text

#### Scenario: Text mode ignores the style

- **GIVEN** a pane default and a block `boxStyle`
- **WHEN** the host inserts the block in `'text'` mode
- **THEN** the text enters at the caret and the document gains no text box

### Requirement: Text box sized to its text

In `'textbox'` mode a block with content SHALL give a text box that fits its text. The width SHALL be the longest unwrapped line plus the insets, up to half the page width, and SHALL stay fixed while the user types. The box SHALL keep `a:spAutoFit`, so its height follows its text. The saved extent SHALL hold the fitted size.

#### Scenario: A short block gives a narrow box

- **GIVEN** an editable document with a Letter page (612 pt wide) and the pane in `'textbox'` mode
- **WHEN** the host inserts a block with `text: 'Nome:'`
- **THEN** the box width is the width of `"Nome:"` plus the insets, less than 306 pt
- **AND** the box height is one line plus the top and bottom insets
- **AND** the box XML holds `<a:spAutoFit/>`, and `wp:extent` and `a:ext` hold the fitted size

#### Scenario: A long block wraps at half the page width

- **GIVEN** an editable document with a Letter page and the pane in `'textbox'` mode
- **WHEN** the host inserts a block with one line wider than 306 pt
- **THEN** the box is 306 pt wide and the line wraps inside the box
- **AND** the box height holds all the lines, and no text clips

#### Scenario: The widest paragraph sets the width

- **GIVEN** the pane in `'textbox'` mode
- **WHEN** the host inserts a block with `text: 'Nome:\nData de nascimento:'`
- **THEN** the box width is the width of `"Data de nascimento:"` plus the insets
- **AND** the box height holds two lines

#### Scenario: Typing keeps the width and grows the height

- **GIVEN** a text box inserted from a short block
- **WHEN** the user types text past the right edge of the box
- **THEN** the box width does not change
- **AND** the text wraps, and the box height grows to hold it

#### Scenario: A tall box near the page bottom stays on the page

- **GIVEN** the pane in `'textbox'` mode
- **WHEN** the user drops a block with ten paragraphs near the bottom edge of page 1
- **THEN** the whole box is on page 1, and its bottom edge is at or above the page bottom

#### Scenario: A block without content keeps the default size

- **GIVEN** the pane in `'textbox'` mode
- **WHEN** the host inserts a block with `text: ''`
- **THEN** the box has the default engine size and `<a:noAutofit/>`

#### Scenario: The toolbar text box keeps its fixed size

- **GIVEN** an editable document
- **WHEN** the user runs `insertTextBox` without `fit`
- **THEN** the box has the fixed engine size and `<a:noAutofit/>`, as before this change

#### Scenario: A refused fit keeps the text

- **GIVEN** an engine that refuses `fitTextBoxToText`
- **WHEN** the host inserts a block in `'textbox'` mode
- **THEN** the insertion result is `{ ok: true }`, and the box holds the text at its starting size

### Requirement: Text box style values are checked at the Angular boundary

The adapter SHALL skip a style value that is not valid, and the style SHALL NOT refuse the insertion of the text. A color SHALL be `RRGGBB`, `#RRGGBB`, or a theme color; `transparency` SHALL run from 0 to 1; `widthPt` SHALL run from 0.25 to 1584; `dash` SHALL be a known preset. A style without a fill or an outline value SHALL give a transparent box without an outline.

#### Scenario: An invalid value is skipped

- **GIVEN** a block with `boxStyle: { fill: { color: 'red', transparency: 2 }, outline: { color: '00B050', widthPt: 0.1, dash: 'zigzag' } }`
- **WHEN** the host inserts the block in `'textbox'` mode
- **THEN** the insertion result is `{ ok: true }` and the box holds the text
- **AND** the box has no fill, because the fill has no valid value, and its outline takes only the valid color `00B050`

### Requirement: Rich-text block HTML stays inert outside the engine paste lane

The engine paste boundary SHALL sanitize block `html`. The Angular layer SHALL never write `html` into the DOM, and the pane filter SHALL match `text`, never `html`. An engine clipboard refusal SHALL refuse the insertion with the engine reason and restore the previous selection.

#### Scenario: Hostile HTML loses its active content

- **GIVEN** an editable document with the caret in a body paragraph
- **WHEN** the host inserts a block whose `html` holds `<script>`, an `onclick` attribute, a `javascript:` link, a `data:` image, a remote `src`, and a CSS `url()`
- **THEN** no script, event handler, `javascript:` or `data:` target, or remote reference reaches the document
- **AND** the browser makes no network request for the block
- **AND** the safe text of the block lands in the document

#### Scenario: The pane never renders block HTML

- **GIVEN** an open pane with a block whose `html` is `'<img src=x onerror=alert(1)><b>Bold</b>'` and whose `text` is `'Bold'`
- **WHEN** the default card renders
- **THEN** the card shows `description` or `text` as text content
- **AND** the pane DOM holds no element made from `html`

#### Scenario: The filter matches the plain text only

- **GIVEN** an open pane with a block whose `text` is `'Assinatura'` and whose `html` is `'<p><b>Assinatura</b></p>'`
- **WHEN** the user types `b>` in the filter
- **THEN** the card does not match
- **AND** typing `assin` matches the card

#### Scenario: An engine clipboard refusal keeps the selection

- **GIVEN** an editable document with the caret in the first paragraph
- **WHEN** the user drops a block over the second paragraph and the engine refuses its `html` as `unsupported-content`
- **THEN** the document does not change
- **AND** the caret returns to the first paragraph
- **AND** `(textBlockInsert)` emits with `result.ok === false` and the engine reason

### Requirement: Angular CDK drag-drop with visible invalid drop-target feedback

Each card in `<docx-editor-text-blocks>` SHALL drag with Angular CDK drag-drop. During drag move, `evaluateTextBlockDropTarget` SHALL validate the pointer in the active mode without moving the caret, and the UI SHALL visibly mark invalid drop targets. In `'text'` mode any editable text position SHALL be valid. `'textbox'` mode SHALL also refuse `suggestingMode`, `nonBodyStory`, and `insideTable`.

#### Scenario: Dragging outside the pages shows the refusal

- **GIVEN** an editable document
- **WHEN** the user drags a card over the area outside every painted page
- **THEN** `evaluateTextBlockDropTarget` returns `{ valid: false, reason: 'outsidePage' }`
- **AND** the caret does not move
- **AND** the preview and the overlay status show the localized reason

#### Scenario: Dragging over a closed header outlines the band

- **GIVEN** a document with a closed header
- **WHEN** the pointer is over the painted `[data-docx-hf]` band
- **THEN** `evaluateTextBlockDropTarget` returns `{ valid: false, reason: 'outsidePage', invalidRect }` with the band rectangle
- **AND** the overlay outlines `invalidRect`

#### Scenario: Text box mode outlines a table under the pointer

- **GIVEN** an editable document containing a table on page 1 and the pane in `'textbox'` mode
- **WHEN** the user drags a card over a painted `.docx-table-cell`
- **THEN** `evaluateTextBlockDropTarget` returns `{ valid: false, reason: 'insideTable', invalidRect }`
- **AND** the caret does not move
- **AND** the preview shows the localized reason and the overlay outlines `invalidRect`

#### Scenario: Text box mode refuses suggesting mode and a header story

- **GIVEN** an editor in suggesting mode, or an editor that edits its header
- **WHEN** `evaluateTextBlockDropTarget` runs in `'textbox'` mode
- **THEN** it returns `{ valid: false, reason: 'suggestingMode' }` or `{ valid: false, reason: 'nonBodyStory' }`

#### Scenario: Text mode: viewing mode refuses, and suggesting mode and table cells accept

- **GIVEN** an editor in viewing mode
- **WHEN** `evaluateTextBlockDropTarget` runs over a body paragraph
- **THEN** it returns `{ valid: false, reason: 'readOnly' }`
- **GIVEN** an editor in suggesting mode, or a pointer over a table cell paragraph
- **WHEN** `evaluateTextBlockDropTarget` runs
- **THEN** it returns `{ valid: true, position }`

### Requirement: Drop at screen coordinates preserves document and selection on refusal

Releasing a dragged card (`cdkDragEnded`) SHALL call `insertDocxTextBlockAtPoint` with `event.dropPoint` and the active mode, clear the invalid overlay, and emit `(textBlockInsert)`. In `'text'` mode the text SHALL land at the engine position under the drop point. In `'textbox'` mode the text box SHALL anchor to the paragraph under the drop point. When the drop point is invalid or refused by the engine, the document and previous selection SHALL remain unchanged.

#### Scenario: Dropping a card on a body paragraph inserts the text at the drop offset

- **GIVEN** an editable document with two body paragraphs
- **WHEN** the user drags a card from `<docx-editor-text-blocks>` and releases it over the second paragraph
- **THEN** the card's text lands in the second paragraph at the offset under the drop point
- **AND** `(textBlockInsert)` emits with `result.ok === true` and the drop point

#### Scenario: Dropping a card in text box mode anchors the text box to the target paragraph

- **GIVEN** an editable document with two body paragraphs and the pane in `'textbox'` mode
- **WHEN** the user releases a card over the second paragraph
- **THEN** a floating text box containing the card's text is anchored to the second paragraph
- **AND** `(textBlockInsert)` emits with `mode: 'textbox'`, `result.ok === true`, and the drop point

#### Scenario: Dropping a card on a table cell in text mode inserts the text in the cell

- **GIVEN** an editable document with a table
- **WHEN** the user releases a card over a table cell paragraph
- **THEN** the card's text lands in that cell

#### Scenario: Dropping a card outside the pages changes nothing

- **GIVEN** an editable document with the caret in the first paragraph
- **WHEN** the user releases a card outside the pages
- **THEN** the document does not change
- **AND** the caret stays in the first paragraph
- **AND** the overlay clears and `(textBlockInsert)` emits with `result.ok === false`
