# report-template-designer Specification

## Purpose

Lets a person author a report template in the open editor: place, list, change, and remove `dx:` markers, see the markers in the page, check the template while it changes, and preview it with sample data.

## Requirements

### Requirement: Designer output is an ordinary template

A template that the designer saves SHALL be a DOCX that `validateTemplate` and `fillTemplate` read with no designer-specific content. The designer SHALL write only `dx:` tags and kinds that the `report-template-model` grammar defines, and it SHALL write lists in the rich text content form, not as `w15:repeatingSection`.

#### Scenario: Fill a designed template

- **WHEN** a person designs a template with a field, a row band list, and a condition, and saves it
- **THEN** `fillTemplate` fills the saved bytes with no `error` problem

#### Scenario: Open a Word template

- **WHEN** the designer opens a template authored in Word with a `w15:repeatingSection` list
- **THEN** the marker outline shows the list, and the designer keeps the section form on save

### Requirement: Insert a field marker

The designer SHALL insert a `dx:field` marker for a catalog path at the selection. At a collapsed caret, it SHALL insert an empty plain text control with the `contentLocked` lock and put the caret after it. Text typed at either edge of the field SHALL land beside it. The text of the field SHALL NOT change by typing, but Delete or Backspace SHALL select the whole field and a second press SHALL remove it. Report fill SHALL take the content lock off each `dx:` control before it writes values. Over a selection inside one paragraph, it SHALL wrap the selected text. The path SHALL be written relative to the list scope at the caret, or with `$.` for a root path inside a list. The control title SHALL be the readable path.

#### Scenario: Field at the caret inside a list

- **WHEN** the caret is in a row of the `dx:list:dias` band and the person inserts `$.company`
- **THEN** an empty plain text control with the tag `dx:field:$.company` sits at the caret
- **AND** its content is locked and the caret is after it

#### Scenario: Field from a path outside the scope

- **WHEN** the caret is in the `dx:list:vendas` band and the person asks to insert `dias[].DTACOMP`
- **THEN** the insert is refused with `out-of-scope` and the document does not change

### Requirement: Insert a keyword marker

The designer SHALL insert a `{{ path }}` keyword at the caret as text, when the person chooses the keyword form. The path SHALL follow the same scope rule as a field marker.

#### Scenario: Keyword in a heading

- **WHEN** the caret is in the root scope and the person inserts `title` as a keyword
- **THEN** the paragraph holds the text `{{ title }}` at the caret

### Requirement: Typed keyword becomes a field

When typed fields are on, a `{{ path }}` keyword that the person closes by typing `}}` SHALL become an empty `dx:field` plain text control with the `contentLocked` lock, and the caret SHALL be after it. The tag SHALL hold the path as typed. The conversion SHALL be its own undo step, so undo gives the keyword text back. A keyword that is pasted or written by a command, text between braces that is not a valid path, and a conversion that the store refuses SHALL stay text. The report designer SHALL turn typed fields on for each surface.

#### Scenario: Typed keyword in a heading

- **WHEN** typed fields are on and the person types `{{ title }}` in a heading
- **THEN** the keyword text is gone and an empty plain text control with the tag `dx:field:title` sits where it began

#### Scenario: Undo after a typed field

- **WHEN** a typed keyword became a field and the person presses undo
- **THEN** the paragraph holds the text `{{ title }}` again

### Requirement: Wrap the selection as a list or a condition

The designer SHALL wrap the selected blocks in a block-level control, or the selected rows of one table in a row-level control, with a `dx:list`, `dx:if`, or `dx:unless` tag. A selection inside one paragraph SHALL give an inline control for `dx:if` and `dx:unless`, and SHALL be refused for `dx:list`. A list path SHALL be a catalog entry of type `list` in the scope.

#### Scenario: Wrap rows as a list

- **WHEN** the selection covers cells in rows 2 to 4 of a table and the person wraps it as the list `dias`
- **THEN** rows 2 to 4 are in a row-level control with the tag `dx:list:dias`

#### Scenario: List over text in one paragraph

- **WHEN** the selection is three words in one paragraph and the person wraps it as a list
- **THEN** the wrap is refused with `invalid-level`

#### Scenario: List path that is not a list

- **WHEN** the person wraps rows as the list `company`, and `company` is text
- **THEN** the wrap is refused with `not-a-list`

### Requirement: Wrap a picture as an image marker

The designer SHALL wrap a selected inline picture in a picture control with a `dx:image` tag. The path SHALL be a catalog entry of type `image`, or a path with no schema entry.

#### Scenario: Image marker on a logo

- **WHEN** the person selects the inline logo picture and wraps it as `logo`
- **THEN** the picture is in a picture control with the tag `dx:image:logo`

### Requirement: Marker outline

The designer SHALL return the markers of the open document in document order across body, header, and footer stories. Each entry SHALL give the kind, the path, the level, the story, the list scope, the parent list marker, and a position that the editor can select. The outline SHALL update after each document change.

#### Scenario: Outline of the sales template

- **WHEN** the designer opens `template-sales-by-date.docx`
- **THEN** the outline shows `dias`, with `vendas` under it, with `produtos` under that, and the header fields in the header story

#### Scenario: Select a marker

- **WHEN** the person selects the `vendas` entry of the outline
- **THEN** the editor selects the content of that control and scrolls it into view

### Requirement: Change and remove a marker

The designer SHALL change the kind or the path of a marker in one undo step, by a change of its tag and title. A field that shows its prompt SHALL show the new field name. The own lock of the control SHALL NOT refuse the change, and SHALL stay. It SHALL refuse a kind that the control level does not allow with `invalid-level`. Removal SHALL remove the control and keep its content, or remove the keyword text.

#### Scenario: Rename a list path

- **WHEN** the person changes the path of the `vendas` list to `sales`
- **THEN** the tag becomes `dx:list:sales` and the rows stay unchanged

#### Scenario: Rename an empty field

- **WHEN** the person changes the path of an empty `title` field to `company`
- **THEN** the tag becomes `dx:field:company`, the field shows `company`, and it stays content-locked

#### Scenario: Remove a row list

- **WHEN** the person removes the `produtos` list marker
- **THEN** its rows stay in the table with no control around them

### Requirement: Invalid markers in the outline

A `dx:` control whose tag cannot be read (`invalid-tag` or `invalid-path`) SHALL stay in the marker outline as an `invalid` entry in document order, so that the person can change or remove it. A change of an `invalid` entry SHALL keep the kind of its tag when that kind is known. The designer SHALL refuse it with `invalid-level` when the tag names no known kind and the change gives none.

#### Scenario: Fix a broken path

- **WHEN** the person changes the path of the `vendas` list to `total+tax`, and then changes the path of its `invalid` entry to `vendas`
- **THEN** the outline lists the control as an `invalid` entry between the two changes, and the tag is `dx:list:vendas` after the second change

#### Scenario: Unknown kind

- **WHEN** the document holds a control tagged `dx:loop:items` and the person changes only its path
- **THEN** the designer refuses the change with `invalid-level`

### Requirement: Live template validation

The designer SHALL validate the current document and schema after each change, at most once each 500 ms while changes continue. Each problem SHALL keep its code and severity from `validateTemplate`, and SHALL carry a position in the document when it concerns a marker or a keyword.

#### Scenario: Broken path

- **WHEN** the person changes a field path to `total+tax`
- **THEN** the problems list holds `invalid-path` with the position of that control

#### Scenario: Problem fixed

- **WHEN** the person then changes the path to `total`
- **THEN** the `invalid-path` problem goes away after the next validation

### Requirement: Design view markers

In design view, each row-level `dx:list`, `dx:if`, or `dx:unless` SHALL show a bracket beside its rows, nested by depth, with its kind and path as a label in the margin. A `dx:field` SHALL show no label. Each other `dx:` control SHALL show its kind and path on its start edge only while the caret or the pointer is on it. Labels and brackets SHALL be page furniture: not selectable, not saved, not in the PDF export, and not shown in preview.

#### Scenario: Band brackets

- **WHEN** the sales template is open in design view
- **THEN** three nested brackets show beside the table for `dias`, `vendas`, and `produtos`

#### Scenario: Field shows its path

- **WHEN** the person inserts the `empresa` field at the caret in design view
- **THEN** the field shows its dashed box with the prompt `empresa`, the name the fields pane shows, and no label
- **WHEN** the person moves the caret or the pointer into the field
- **THEN** the field still shows no label

#### Scenario: Export from design view

- **WHEN** the person exports a PDF in design view
- **THEN** the PDF holds no label and no bracket

### Requirement: Preview with sample data

The designer SHALL fill the current document with the sample data and the schema through the configured report filler, and SHALL show the filled report read-only. The design document, its selection, and its undo history SHALL stay unchanged. Each fill warning SHALL link to the marker whose path it names. A refused fill SHALL show its rejection code and SHALL stay in design view.

#### Scenario: Preview and return

- **WHEN** the person edits the template, opens the preview, and returns to design view
- **THEN** the caret and the undo history are the same as before the preview

#### Scenario: Warning link

- **WHEN** the preview fill warns `missing-value` for `customer.name`
- **THEN** the warning selects the `customer.name` marker in design view

#### Scenario: No sample data

- **WHEN** the person opens the preview with no sample data
- **THEN** the preview fills with an empty object, and every field shows as empty with a `missing-value` warning

### Requirement: Validation cost

Live validation after an edit SHALL give the same problems as a validation of the whole revision from the start. On the reference machine of the validation benchmark, after one text edit, validation SHALL take at most 50 ms (median) on the 15-page report and at most 100 ms (median) on the 300-page report.

#### Scenario: Same result as a full validation

- **WHEN** the person edits one paragraph and live validation runs
- **THEN** its problems equal the problems of `validateTemplatePackage` over the same revision

#### Scenario: Large template budget

- **WHEN** the validation benchmark runs with 4,100 sales on 300 pages
- **THEN** the median time of validation after an edit is at most 100 ms

### Requirement: Marker walk shared for each revision

The marker outline and live validation SHALL read the markers of one revision from one walk. A part that an edit did not change SHALL NOT be walked again for its markers or its fonts.

#### Scenario: Edit in the body

- **WHEN** the person types in the body, and the template has a header and a footer with markers
- **THEN** the next outline and validation do not walk the header and footer parts again

### Requirement: Insert a list table

The designer SHALL insert a list table at a collapsed caret from a list path and one or more columns. Each column SHALL have a header label and a field path of the list item. The table SHALL have one header row marked to repeat on each page, and one row band `dx:list` with one `dx:field` marker for each column. The insert SHALL be one undo step.

#### Scenario: Sales table

- **WHEN** the person inserts a list table for `vendas` with the columns `NOTA` ("Nota") and `TOTAL` ("Total")
- **THEN** the document holds a two-column table whose first row shows "Nota" and "Total" and repeats on each page
- **AND** its second row is a `dx:list:vendas` row band that holds `dx:field:NOTA` and `dx:field:TOTAL`
- **AND** one undo removes the whole table

#### Scenario: Table inside a list

- **WHEN** the caret is in the `dias` band and the person inserts a list table for `dias.vendas`
- **THEN** the row band carries the tag `dx:list:vendas`, relative to the scope at the caret

### Requirement: List table refusals

The list table action SHALL refuse a path that is not a list, a column path that is not in the scope of the list item, a selection that is not collapsed, and a caret in a part that cannot hold a table. A refusal SHALL change nothing and SHALL give a code and a reason.

#### Scenario: Not a list

- **WHEN** the person inserts a list table for `empresa`, which is text
- **THEN** the action returns the code `not-a-list`, and the document does not change

### Requirement: List table totals row

When the person asks for a totals row, the table SHALL get one more row after the row band, outside it. That row SHALL hold a `dx:sum` marker in each chosen numeric column and the label "Total" in the first column that has no sum.

#### Scenario: Totals row

- **WHEN** the person inserts the sales table with a totals row and chooses `TOTAL` as a sum column
- **THEN** the third row holds "Total" in the `NOTA` column and `dx:sum:vendas.TOTAL` in the `TOTAL` column

### Requirement: Insert an aggregate marker

The designer SHALL insert a `sum`, `count`, `avg`, `min`, or `max` marker for a catalog path at a collapsed caret, with the lock and caret rules of a field marker. It SHALL refuse a path that reaches no list with `aggregate-without-list`, and a numeric aggregate of a path whose catalog type is not `number` or `currency` with `aggregate-type`.

#### Scenario: Day total

- **WHEN** the caret is in the `dias` band, after the sales table, and the person inserts a `sum` of `dias.vendas.TOTAL`
- **THEN** a `dx:sum:vendas.TOTAL` control sits at the caret

### Requirement: Insert a system field

The designer SHALL insert the issue time as a `dx:sys:now` control at a collapsed caret in any story. It SHALL insert the page number and the total page count as Word `PAGE` and `NUMPAGES` fields at a collapsed caret in a header or a footer, and SHALL refuse them in the body with `not-in-header-footer`.

#### Scenario: Footer page count

- **WHEN** the caret is in the footer and the person inserts the total page count
- **THEN** the footer holds a `NUMPAGES` field, which design view shows with the current page count

#### Scenario: Page number in the body

- **WHEN** the caret is in the body and the person inserts the page number
- **THEN** the action returns the code `not-in-header-footer`, and the document does not change

### Requirement: Change a condition

`retagTemplateMarker` SHALL set or remove the comparison of an `if` or `unless` marker. A comparison that does not parse SHALL be refused with `invalid-comparison`, and the marker SHALL not change.

#### Scenario: Add a threshold

- **WHEN** the person changes the `dx:if:valor` marker to the operator `<` and the literal `0`
- **THEN** the marker tag becomes `dx:if:valor<0`

### Requirement: Design view labels of new markers

Design view SHALL label an aggregate marker with its kind and path, such as `Σ vendas.TOTAL` for a sum, a condition with its comparison, and the issue time marker with a translated name.

#### Scenario: Comparison label

- **WHEN** design view shows a `dx:if:valor<0` control
- **THEN** its label shows `valor < 0`

### Requirement: Check a drop position for a catalog entry

The designer SHALL check whether a catalog entry can drop at a document position of the active story, without a change to the selection or the document. A field entry SHALL be valid where a field marker insert at a collapsed caret is valid. A list entry SHALL be valid where a list table insert at a collapsed caret is valid.

#### Scenario: Field in the scope of its list

- **WHEN** the person checks `dias[].vendas[].TOTAL` at a position in a row of the `dx:list:vendas` band
- **THEN** the check is valid
- **AND** the selection and the document do not change

### Requirement: Drop check refusals

An invalid drop check SHALL carry the refusal code that the insert gives at that position, such as `out-of-scope`, `not-a-list`, or `no-table-here`. A position inside content that the user cannot edit, such as the text of another field, SHALL be refused with `locked`. A position that no longer names a paragraph of the active story SHALL be refused with `notFound`.

#### Scenario: Field outside the scope

- **WHEN** the person checks `dias[].DTACOMP` at a position in a row of the `dx:list:vendas` band
- **THEN** the check is refused with `out-of-scope`

#### Scenario: Position inside another field

- **WHEN** the person checks `empresa` at a position inside the content of an existing `dx:field` control
- **THEN** the check is refused with `locked`

### Requirement: Insert a field marker at a position

The designer SHALL insert a `dx:field` marker for a catalog path at a given position of the active story, as one undo step. The marker SHALL be the same as the marker of an insert at a collapsed caret at that position, and the caret SHALL be after it. A refused insert SHALL keep the document and SHALL put back the selection from before the call.

#### Scenario: Insert in a table cell

- **WHEN** the person inserts `dias[].vendas[].NOTA` at a position in an empty cell of the `dx:list:vendas` band
- **THEN** the cell holds an empty plain text control with the tag `dx:field:NOTA`, and the caret is after it
- **AND** one undo removes the control

#### Scenario: Refused insert keeps the selection

- **WHEN** the caret is in the title and the person inserts `dias[].DTACOMP` at a position in the `dx:list:vendas` band
- **THEN** the insert is refused with `out-of-scope`
- **AND** the document does not change and the caret stays in the title

### Requirement: Show the design grid

The designer SHALL show a given column grid on the pages of the current surface, and SHALL hide it when given none. Showing or hiding the grid SHALL change neither the document, nor the selection, nor the undo history. A surface that the editor mounts later SHALL start with no grid shown. With no mounted surface, the call SHALL report that nothing changed.

#### Scenario: Show and hide

- **WHEN** the host shows a grid of 12 columns, then hides it
- **THEN** the pages show the grid lines, then show none, and undo has no step for either change

#### Scenario: No surface

- **WHEN** the host shows a grid before a document is open
- **THEN** the call reports that nothing changed

### Requirement: Field markers in a text box

When the caret is in the story of a text box, the designer SHALL insert a field, keyword, or aggregate marker there with the rules of a caret in the paragraph that anchors the box: the same list scope, the same lock, and the same refusals. The drop check SHALL accept a position in a text box with the same rules.

#### Scenario: Field typed into a text box

- **WHEN** the caret is in a text box anchored in a body paragraph, and the person inserts the field `company`
- **THEN** the text box holds a `dx:field:company` control with the field lock, and undo removes it in one step

#### Scenario: Scope of a text box in a band

- **WHEN** the caret is in a text box anchored in a paragraph of the `items` list prototype, and the person inserts the field `items[].sku`
- **THEN** the control tag is `dx:field:sku`

### Requirement: Outline entries of text box markers

The marker outline SHALL list a marker in a text box in document order, at the place of the anchor of the box, with the story of the part that holds the box. Activating that entry SHALL put the selection on the marker in the box.

#### Scenario: Outline entry of a text box field

- **WHEN** a body text box holds `dx:field:company` and the person selects its outline entry
- **THEN** the selection is on the control in the text box

### Requirement: Insert a field in a new text box

The designer SHALL insert a floating text box that holds one `dx:field` marker for a catalog path, as one undo step. The host SHALL give a page and a position relative to the margin box of that page. The box SHALL anchor to the body paragraph under that position, SHALL be at that position, and SHALL fit its text. The field SHALL be written as a field insert at a collapsed caret in the anchor paragraph would write it. The caret SHALL go after the field in the box.

#### Scenario: Field box on the page

- **WHEN** the host asks for the field `company` in a box at 72 pt from the left and 36 pt from the top of the margin box of page 1
- **THEN** a floating text box is at that place, holds a `dx:field:company` control, and one undo removes the box

### Requirement: Field box refusals

The field box command SHALL refuse where a text box insert refuses (a header, a footer, a note, a table cell, a read-only document, or suggesting mode) with the code of that refusal. It SHALL refuse a path that a field insert at the anchor paragraph refuses, with the code of the field refusal. A refusal SHALL change neither the document nor the selection.

#### Scenario: Field box in a table

- **WHEN** the position is in a table cell
- **THEN** the command is refused, and the document does not change

#### Scenario: Field box out of scope

- **WHEN** the position is in a body paragraph outside every list, and the path is `items[].sku`
- **THEN** the command is refused with `out-of-scope`
