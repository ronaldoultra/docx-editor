# Spec Delta

## ADDED Requirements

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
