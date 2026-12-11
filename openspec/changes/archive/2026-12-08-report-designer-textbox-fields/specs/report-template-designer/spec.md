# Spec Delta

## ADDED Requirements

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
