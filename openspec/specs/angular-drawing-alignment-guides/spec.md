# angular-drawing-alignment-guides Specification

## Purpose

Shows alignment guides in the Angular adapter while you move a floating box or drag a text block onto a page, and lets the host configure snapping.

## Requirements

### Requirement: A moved floating box snaps and shows guides

While you drag an anchored floating box in the body, the preview SHALL snap through the engine snap method and SHALL show the guides of the result. The committed position SHALL be the position of the last preview.

#### Scenario: Move two boxes to the same line

- **GIVEN** two floating text boxes on one page
- **WHEN** you drag the second box so that its top is near the top of the first box
- **THEN** the preview top is at the top of the first box and a horizontal guide shows
- **AND** after you release, the second box is at the preview position

#### Scenario: Guides go away after the drag

- **WHEN** you release or cancel the drag
- **THEN** no guide shows

#### Scenario: An axis that cannot move does not snap

- **WHEN** the box position on one axis uses an alignment, not an offset
- **THEN** that axis does not snap and shows no guide

### Requirement: Alt turns snapping off during a drag

While you hold Alt during a move or a text block drag, the adapter SHALL not snap and SHALL show no guides.

#### Scenario: Hold Alt during a move

- **WHEN** you hold Alt while you drag a box near another box
- **THEN** the box follows the pointer exactly and no guide shows

### Requirement: A text block drop in text box mode snaps and anchors to the margin

In `'textbox'` mode, while you drag a card over a page, the adapter SHALL show a ghost of the planned box, snapped, with its guides. On a drop, the box SHALL be inserted at the snapped position, anchored to the margin.

#### Scenario: Drop a block next to another block

- **GIVEN** a floating text box on the page and the pane in `'textbox'` mode
- **WHEN** you drag a card so that the ghost top is near the top of that box, and drop it
- **THEN** the new box top is at the top of the existing box
- **AND** the new box anchors to the margin on both axes

#### Scenario: Drop outside the body

- **WHEN** the planned box query gives `null` under the pointer
- **THEN** no ghost and no guide show, and the existing invalid drop feedback stays the same

#### Scenario: Text mode is unchanged

- **WHEN** the pane is in `'text'` mode
- **THEN** no ghost and no guide show, and the drop inserts text as before

### Requirement: The host configures snapping with a snap input

`<docx-editor>` and `<docx-editor-text-blocks>` SHALL accept a `snap` input: `false` turns snapping off, `true` or absent uses the defaults, and an options object sets `lines`, `objects`, `page`, `drawingGrid`, `columnGrid`, and `thresholdPx`. By default lines, objects, page, and the drawing grid are on, and the column grid is off.

#### Scenario: Snapping off

- **WHEN** the host sets `[snap]="false"`
- **THEN** a move and a drop follow the pointer exactly and no guide shows

#### Scenario: Column grid on

- **WHEN** the host sets a column grid of 12 columns
- **THEN** a box snaps to the column edges during a move and a drop

#### Scenario: The threshold follows the zoom

- **WHEN** the zoom changes
- **THEN** the snap distance on screen stays `thresholdPx` CSS pixels

### Requirement: Guides do not change the document or steal input

Guides SHALL be view furniture: `contenteditable=false`, `aria-hidden`, no pointer events, and colored only by `--doc-*` tokens. Guides SHALL not be painted on the page canvas, printed, or saved.

#### Scenario: A guide under the pointer

- **WHEN** you release the pointer over a guide
- **THEN** the release goes to the drag and the caret does not move

#### Scenario: Print with guides

- **WHEN** you print during a session that used guides
- **THEN** the printed pages show no guide
