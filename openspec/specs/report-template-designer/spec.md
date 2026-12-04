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
