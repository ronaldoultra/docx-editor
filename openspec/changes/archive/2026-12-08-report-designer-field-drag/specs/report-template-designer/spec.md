# Spec Delta

## ADDED Requirements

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
