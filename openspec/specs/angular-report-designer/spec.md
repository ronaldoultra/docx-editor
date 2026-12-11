# angular-report-designer Specification

## Purpose

Gives Angular hosts a `<docx-report-designer>` component that authors, checks, previews, and saves report templates and their schemas with the template designer of the engine.

## Requirements

### Requirement: Designer inputs

`<docx-report-designer>` SHALL take the inputs `template` (DOCX bytes, optional), `schema` (template schema JSON, optional), and `sampleData` (a plain object, optional). With no `template`, it SHALL open a blank document. A new `template` reference SHALL open the new template and SHALL drop the undo history. A new `schema` or `sampleData` reference SHALL update the catalog and the problems, and SHALL NOT change the document.

#### Scenario: Blank template

- **WHEN** the host sets no `template`
- **THEN** the designer opens a blank document in design view

#### Scenario: New sample data

- **WHEN** the host sets a new `sampleData` reference while the person edits
- **THEN** the **Fields** pane updates, and the document, the caret, and the undo history stay the same

### Requirement: Save the template and the schema

The component SHALL give `save()`, which returns the template DOCX bytes and the schema JSON object, and SHALL emit `templateChange` with both after each `save()`. The schema SHALL hold the formats that the person set in the inspector, and the inferred types of every used path that has no format. The saved template SHALL hold no design view label or bracket.

#### Scenario: Save after a format change

- **WHEN** the person sets `dias[].vendas[].TOTAL` to `currency` `BRL` and the host calls `save()`
- **THEN** the returned schema declares that path as `currency` with `BRL`, and `templateChange` emits the same bytes and schema

#### Scenario: Save with errors

- **WHEN** the template holds an `error` problem and the host calls `save()`
- **THEN** `save()` still returns the bytes, and the result lists the `error` problems

### Requirement: Fields pane

The **Fields** pane SHALL show the field catalog as a tree. It SHALL mark the paths that are out of scope at the caret as unavailable, with the reason. Activating an available path SHALL insert a field marker at the caret. A list entry SHALL offer "wrap as list". The pane SHALL be operable with the keyboard.

#### Scenario: Insert from the pane

- **WHEN** the caret is in the root scope and the person activates `company`
- **THEN** a `dx:field:company` control sits at the caret, and focus returns to the document

#### Scenario: Out of scope entry

- **WHEN** the caret is in the `vendas` band
- **THEN** `dias[].DTACOMP` shows as unavailable

### Requirement: Structure pane

The **Structure** pane SHALL show the marker outline as a tree. Activating an entry SHALL select the marker in the document. Each entry SHALL give rename and remove actions.

#### Scenario: Remove from the pane

- **WHEN** the person removes the `produtos` entry
- **THEN** the marker is removed, its rows stay, and the pane no longer shows the entry

### Requirement: Marker inspector

The inspector SHALL show the marker at the caret: its kind, its path, and the schema format of the path. It SHALL edit the path and the kind of the marker, and the type, decimals, currency, date pattern, and boolean labels of the format. An invalid date pattern SHALL show the schema error and SHALL NOT change the schema.

#### Scenario: Bad date pattern

- **WHEN** the person types the pattern `dd/QQ/yyyy`
- **THEN** the inspector shows the schema error, and the schema keeps the previous pattern

### Requirement: Problems pane

The **Problems** pane SHALL list the live validation problems with a translated message, the severity, and the path. Activating a problem SHALL move to its position. The pane SHALL show the count of `error` problems in its title.

#### Scenario: Move to a problem

- **WHEN** the person activates an `invalid-path` problem
- **THEN** the editor selects the control that holds the path

### Requirement: Design and preview switch

The component SHALL give a **Design** / **Preview** switch. Preview SHALL use the `DocxReportFiller` that the host provides through `provideDocxReportFiller()`, or the default filler. Preview SHALL be read-only. Fill warnings SHALL show in the **Problems** pane as preview warnings.

#### Scenario: Preview in a worker

- **WHEN** the host provides a Web Worker filler and the person opens the preview
- **THEN** the fill runs through that filler and the filled report shows read-only

#### Scenario: Return from preview keeps the design state

- **WHEN** the person places the caret, types text, opens the preview, and returns to design view
- **THEN** the caret is at the same position, and one undo removes the typed text

### Requirement: Report chrome slots

The chrome registry SHALL hold a `report` group with the slots `report.insertField`, `report.insertListTable`, `report.wrapList`, `report.wrapCondition`, `report.wrapImage`, and `report.preview`. Their enabled state SHALL come from `toolbarCommandState`, with a reason when disabled. The slots SHALL be disabled outside a designer.

#### Scenario: Wrap list disabled for a text selection

- **WHEN** the selection is inside one paragraph
- **THEN** `report.wrapList` is disabled with the reason that a list needs blocks or rows

#### Scenario: Insert list table disabled for a range

- **WHEN** the selection is not collapsed
- **THEN** `report.insertListTable` is disabled with the reason that a table goes at the caret

### Requirement: Adapter rules

The component SHALL run the engine outside the Angular zone and SHALL work with and without zone.js. It SHALL import no ProseMirror code and no private engine lane. It SHALL load `@docx-editor.dev/core/template` only when it is created. All user-facing text SHALL come from the i18n catalogs.

#### Scenario: Zoneless host

- **WHEN** a zoneless host renders the designer and the person inserts a field
- **THEN** the **Structure** pane shows the new marker

### Requirement: Insert list table dialog

The **Insert list table** dialog SHALL list the lists in scope at the caret. For the chosen list, it SHALL list the item fields in scope, each with a check box, a header label that defaults to the field name, and an order. It SHALL offer a totals row with a sum check box for each `number` or `currency` column. **Insert** SHALL run the list table action of the designer and SHALL show its refusal reason when it refuses.

#### Scenario: Insert from the dialog

- **WHEN** the person opens the dialog in the root scope, chooses `vendas`, checks `NOTA` and `TOTAL`, and selects **Insert**
- **THEN** the dialog closes, the list table sits at the caret, and focus returns to the document

#### Scenario: Keyboard use

- **WHEN** the person uses only the keyboard in the dialog
- **THEN** the person can choose the list, check and order the columns, and insert the table

### Requirement: Aggregates in the fields pane

The **Fields** pane SHALL offer **Sum**, **Average**, **Minimum**, and **Maximum** for each `number` or `currency` field below a list, and **Count** for each list. Activating one SHALL insert the aggregate marker at the caret.

#### Scenario: Count of sales

- **WHEN** the caret is in the root scope and the person activates **Count** on `vendas`
- **THEN** a `dx:count:vendas` control sits at the caret

### Requirement: System group in the fields pane

The **Fields** pane SHALL show a **System** group with **Page number**, **Total pages**, and **Issue time**. **Issue time** SHALL be available in every scope and every story. **Page number** and **Total pages** SHALL be available only in a header or a footer, and SHALL show the reason elsewhere. Activating an available entry SHALL insert the system field at the caret.

#### Scenario: Issue time in the header

- **WHEN** the caret is in the header and the person activates **Issue time**
- **THEN** a `dx:sys:now` control sits at the caret

#### Scenario: Page number in the body

- **WHEN** the caret is in the body
- **THEN** **Page number** is unavailable, with the reason that page fields go in a header or a footer

### Requirement: Inspector for conditions and aggregates

For an `if` or `unless` marker, the marker inspector SHALL edit the operator, with "is true" as the truthy test, and the literal. For an aggregate marker, it SHALL edit the aggregate kind. For `dx:sys:now`, it SHALL edit the date pattern of the `@now` schema key. An invalid literal SHALL show the reason and SHALL NOT change the marker.

#### Scenario: Threshold from the inspector

- **WHEN** the caret is in a `dx:if:valor` marker and the person chooses `<` and types `0`
- **THEN** the marker tag becomes `dx:if:valor<0`

#### Scenario: Unclosed string

- **WHEN** the person types the string literal `"ABERTA` without the closing quote
- **THEN** the inspector shows the `invalid-comparison` reason, and the marker does not change

### Requirement: Same editing features as the text editor

In design view, the designer SHALL give every editing feature of `<docx-editor>` with the same defaults: the menu bar, the toolbar, the context menu, table editing, header and footer chrome, notes chrome, rulers, the packaged popups and dialogs, the navigation pane, the page number, the loading indicator, the font notice, and the open failure dialog.

#### Scenario: Context menu on a table cell

- **WHEN** the person right-clicks in a table cell of the template
- **THEN** the context menu shows the same table rows as in `<docx-editor>`

#### Scenario: Edit a footer

- **WHEN** the person double-clicks the footer area of a page
- **THEN** the footer opens for editing with the same header and footer chrome as in `<docx-editor>`, and a **Page number** field from the **System** group can go in it

#### Scenario: Content control popup

- **WHEN** the person puts the caret in a field marker
- **THEN** the packaged content control popup of `<docx-editor>` shows

### Requirement: Designer forwards the editor inputs

The designer SHALL take each input and output of `<docx-editor>` that applies to a template, with the same name, type, and default, and SHALL pass it to its design editor. The inputs that open or fill a document, and the edit mode, SHALL stay with the designer and SHALL NOT be forwarded.

#### Scenario: Host fonts

- **WHEN** the host sets `fonts` on the designer
- **THEN** the design pages paint with those fonts, as `<docx-editor>` does with the same value

#### Scenario: Author of edits

- **WHEN** the host sets `author` and the person makes a tracked change in the template
- **THEN** the change has that author

### Requirement: Editor parity is checked

A test SHALL compare the inputs and outputs of `<docx-editor>` with those of the designer. Each `<docx-editor>` input or output SHALL be forwarded or SHALL be in a list of named exclusions with a reason.

#### Scenario: New editor input

- **WHEN** a change adds an input to `<docx-editor>` and does not add it to the designer or to the exclusions
- **THEN** the parity test fails and names the input

### Requirement: Drag a field from the Fields pane

In design view, each available value entry and each available list entry of the **Fields** pane SHALL drag with the pointer. An unavailable entry SHALL NOT drag, and no entry SHALL drag in preview or in a read-only designer. Click and keyboard activation SHALL stay as before.

#### Scenario: Unavailable entry

- **WHEN** an entry of the **Fields** pane shows as unavailable
- **THEN** the person cannot drag it

### Requirement: Drop target feedback

While an entry drags over the page, the component SHALL check the position under the pointer with the designer drop check, and SHALL NOT move the caret. An invalid position SHALL show an outline and the translated reason near the pointer. The feedback SHALL be page furniture: not selectable, not saved, and not in the PDF export.

#### Scenario: Invalid target during the drag

- **WHEN** the person drags `dias[].DTACOMP` over a row of the `dx:list:vendas` band
- **THEN** the component shows the translated `out-of-scope` reason near the pointer
- **AND** the caret does not move

### Requirement: Drop a field on the page

When the person drops a value entry on a valid position, the component SHALL insert the field marker at the position under the pointer as one undo step, and SHALL put focus back on the document.

#### Scenario: Drop a field in a cell

- **WHEN** the person drops `dias[].vendas[].TOTAL` on an empty cell of the `dx:list:vendas` band
- **THEN** the cell holds the `dx:field:TOTAL` control, and focus is in the document after it

### Requirement: Drop a list on the page

When the person drops a list entry on a valid position, the component SHALL move the caret to that position and SHALL open the **Insert list table** dialog with that list chosen.

#### Scenario: Drop a list

- **WHEN** the person drops `vendas` on an empty paragraph in the root scope
- **THEN** the **Insert list table** dialog opens with `vendas` chosen
- **AND** **Insert** puts the list table at the drop position

### Requirement: Invalid drop

A drop on an invalid position, or outside the page, SHALL change neither the document nor the selection, and SHALL show the reason in the status of the **Fields** pane.

#### Scenario: Drop outside the page

- **WHEN** the person drops `empresa` on the gray area between two pages
- **THEN** the document and the selection do not change
- **AND** the pane status shows the reason

### Requirement: Grid toggle

The component SHALL give a **Grid** toggle next to the **Design** / **Preview** switch, with its pressed state exposed to assistive technology. The grid SHALL show by default. The host SHALL be able to read and set the state through a two-way input. The grid SHALL show only in design view. Preview SHALL show no grid, and a return to design view SHALL show it again when the toggle is on.

#### Scenario: Hide the grid

- **WHEN** the person turns the toggle off
- **THEN** the grid lines go away, the host input reads `false`, and the document does not change

#### Scenario: No grid in preview

- **WHEN** the person opens the preview with the grid on
- **THEN** the filled report shows no grid lines

### Requirement: Shown grid and snapping

The shown grid SHALL be the column grid of the `snap` input. When that input sets none, it SHALL be a grid of 12 columns, a 12 pt gutter, and an 18 pt row pitch. While the grid shows, floating boxes and text block drops SHALL snap to the shown grid. While it is hidden, snapping SHALL use the `snap` input as the host gave it. With `snap` set to `false`, the component SHALL show no grid, and the toggle SHALL be disabled.

#### Scenario: Default grid

- **WHEN** the designer opens a template, and the host sets no column grid
- **THEN** design view shows a grid of 12 columns with row lines, and the toggle is pressed

#### Scenario: A box snaps to the shown grid

- **WHEN** the person moves a floating image near the start of a grid column
- **THEN** the image snaps to that column start, and a `grid` guide shows

#### Scenario: Snapping off

- **WHEN** the host sets `snap` to `false`
- **THEN** design view shows no grid, and the toggle is disabled

### Requirement: Field drop mode

The **Fields** pane SHALL give a drop mode with two choices: **In the text**, where a dropped field goes into the text flow, and **Text box**, where a dropped field goes into a new floating text box. The mode SHALL be the two-way `fieldDropMode` input of the component, `'text'` or `'textbox'`, with `'text'` by default. A change of the mode SHALL change neither the document nor the selection. In **Text box** mode, a list entry SHALL NOT drag, and SHALL show a translated reason.

#### Scenario: Default mode

- **WHEN** the host sets no `fieldDropMode`
- **THEN** the **In the text** choice is selected, and a dropped field goes into the text flow

#### Scenario: Mode from the pane

- **WHEN** the person selects **Text box** in the pane
- **THEN** the `fieldDropMode` binding of the host becomes `'textbox'`

### Requirement: Field box drag feedback

In **Text box** mode, while a value entry drags over the page, the component SHALL show the box that the drop would insert, snapped with the snap options of the designer, and the snap guides. The design grid SHALL apply while it shows. A position where the field box command would refuse SHALL show an outline and the translated reason, as an invalid drop does.

#### Scenario: Drag over a table

- **WHEN** the person drags a value entry in **Text box** mode over a table cell
- **THEN** the table shows the invalid outline, and the status of the **Fields** pane shows the reason

### Requirement: Drop a field as a text box

In **Text box** mode, a drop of a value entry on a valid position SHALL insert the field box at the snapped place as one undo step, and SHALL put focus back on the document. A drop with the bypass key of the snap options SHALL insert the box at the unsnapped place. A drop on an invalid position SHALL change neither the document nor the selection.

#### Scenario: Snapped drop

- **WHEN** the person drops `company` in **Text box** mode with the left edge of the planned box 3 px from a painted column line
- **THEN** the new box has its left edge on that line, and it holds a `dx:field:company` control

#### Scenario: Drop on a table

- **WHEN** the person drops a value entry in **Text box** mode on a table cell
- **THEN** the document does not change

#### Scenario: Preview

- **WHEN** the template holds a field box for `company`, and the person opens the preview
- **THEN** the preview shows the company name of the sample data in the box
