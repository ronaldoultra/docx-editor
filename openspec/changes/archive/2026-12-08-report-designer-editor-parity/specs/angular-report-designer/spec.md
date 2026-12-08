# Spec Delta

## MODIFIED Requirements

### Requirement: Design and preview switch

The component SHALL give a **Design** / **Preview** switch. Preview SHALL use the `DocxReportFiller` that the host provides through `provideDocxReportFiller()`, or the default filler. Preview SHALL be read-only. Fill warnings SHALL show in the **Problems** pane as preview warnings.

#### Scenario: Preview in a worker

- **WHEN** the host provides a Web Worker filler and the person opens the preview
- **THEN** the fill runs through that filler and the filled report shows read-only

#### Scenario: Return from preview keeps the design state

- **WHEN** the person places the caret, types text, opens the preview, and returns to design view
- **THEN** the caret is at the same position, and one undo removes the typed text

## ADDED Requirements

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
