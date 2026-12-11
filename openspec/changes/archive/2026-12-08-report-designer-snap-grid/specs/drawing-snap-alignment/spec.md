# Spec Delta

## MODIFIED Requirements

### Requirement: A view-only column grid gives invisible snap points

The host SHALL be able to set a column grid with a column count, a gutter, and an optional row pitch, over the margin box of each page. Column edges SHALL be x snap points. Row lines from the top margin SHALL be y snap points when a row pitch is set. The column grid SHALL not be painted unless a host shows it, and SHALL not change the file.

#### Scenario: Two boxes snap to the same column

- **GIVEN** a column grid of 12 columns and a gutter of 12 pt
- **WHEN** the host snaps a box whose left edge is near the start of column 7
- **THEN** the left edge is at the start of column 7

#### Scenario: No row pitch gives no row points

- **WHEN** the column grid has no row pitch
- **THEN** the column grid gives no y snap points

#### Scenario: Column grid values are bounded

- **WHEN** the host sets a column count below 1 or above 24, or a negative gutter
- **THEN** the editor clamps the value to its range

#### Scenario: A grid that is not shown is not painted

- **WHEN** the host sets a column grid for snapping and does not show it
- **THEN** the pages show no grid lines

## ADDED Requirements

### Requirement: A shown column grid paints its snap points

When a host shows a column grid, the editor SHALL paint it on each page: one vertical line at each column start and each column end, over the height of the margin box, and, when a row pitch is set, one horizontal line at each row line, over the width of the margin box. The painted lines SHALL be at the same positions as the column grid snap points, with the same clamped values, at each zoom.

#### Scenario: Painted lines match the snap points

- **GIVEN** a shown column grid of 12 columns, a gutter of 12 pt, and a row pitch of 18 pt
- **WHEN** a box snaps to the start of column 7 and to the third row line
- **THEN** its left and top edges are on a painted vertical line and a painted horizontal line

#### Scenario: Clamped values paint as they snap

- **WHEN** the host shows a column grid of 40 columns
- **THEN** the page shows the lines of 24 columns

### Requirement: The painted column grid is page furniture

The painted grid SHALL not be selectable, and SHALL not be in the selection or the clipboard. It SHALL not be saved, and SHALL not be in a PDF export or a print. It SHALL show under the document content and SHALL not take pointer events. Showing or hiding it SHALL not change the layout.

#### Scenario: The grid stays out of the document

- **WHEN** the person selects all, copies, saves, and exports a PDF while the grid shows
- **THEN** none of them holds a grid line, and the saved file is the same as with the grid hidden

#### Scenario: Hide the grid

- **WHEN** the host hides the column grid
- **THEN** the pages show no grid lines, and the layout does not change
