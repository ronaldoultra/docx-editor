# Spec Delta

## ADDED Requirements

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
