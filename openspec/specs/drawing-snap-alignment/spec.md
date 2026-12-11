# drawing-snap-alignment Specification

## Purpose

Lets a floating box snap to fixed points on its page (text lines, other boxes, margins, columns, and invisible grid points) and reports the guides that explain each snap.

## Requirements

### Requirement: The engine snaps a box to targets on its page

The editor SHALL take a box in page points, a page index, and snap options, and SHALL return a snapped box with the same size. It SHALL snap each axis on its own, to the nearest target within the threshold. The box size SHALL never change.

#### Scenario: A box near a margin snaps to it

- **GIVEN** a page with a left margin at 72 pt and a threshold of 4 pt
- **WHEN** the host snaps a box whose left edge is at 75 pt
- **THEN** the snapped box has its left edge at 72 pt and the same width and height

#### Scenario: A box far from all targets does not move

- **WHEN** the host snaps a box whose edges are all farther than the threshold from every target
- **THEN** the snapped box is equal to the input box and the result has no guides

#### Scenario: Each axis snaps on its own

- **WHEN** the box is near a target on the x axis only
- **THEN** only the x position changes

### Requirement: Snap targets come from text lines, boxes, and the page

The targets SHALL be: the top and bottom of each body text line on the page, the left, center, and right and the top, middle, and bottom of each other page-content floating box, the page and margin edges, the page center, and the column edges.

#### Scenario: Two boxes align on the same line

- **GIVEN** a floating box with its top at 200 pt on the page
- **WHEN** the host snaps a second box whose top is at 202 pt, within the threshold
- **THEN** the second box top is at 200 pt
- **AND** the result has a horizontal guide at 200 pt that spans both boxes

#### Scenario: A box aligns with a text line

- **WHEN** the top of a box is within the threshold of the top of a body text line
- **THEN** the box top is at the top of that line

#### Scenario: The moving box is not its own target

- **WHEN** the host snaps a box and names its drawing node id as excluded
- **THEN** no target comes from that drawing

#### Scenario: A rotated box uses its bounds

- **GIVEN** a rotated floating box on the page
- **WHEN** the targets are collected
- **THEN** the targets of that box come from its axis-aligned bounds

### Requirement: The Word drawing grid gives invisible snap points

When `settings.xml` sets a drawing grid, its spacing and origin SHALL give snap points on both axes. The origin SHALL be the margin, unless the file sets `w:doNotUseMarginsForDrawingGridOrigin` with explicit origins. The grid SHALL never be painted, and the editor SHALL not write it.

#### Scenario: A box snaps to the drawing grid

- **GIVEN** a document whose drawing grid has a horizontal spacing of 180 twips (9 pt)
- **WHEN** the host snaps a box whose left edge is 2 pt from a grid point and grid snapping is on
- **THEN** the left edge is at that grid point

#### Scenario: A document without a drawing grid

- **WHEN** `settings.xml` sets no drawing grid spacing
- **THEN** the drawing grid gives no snap points

#### Scenario: A hostile grid value is ignored

- **WHEN** `settings.xml` sets a grid spacing that is zero, negative, not an integer, or larger than the page
- **THEN** that axis gives no grid snap points
- **AND** the snap does not allocate memory or loop in proportion to the value

#### Scenario: Save keeps the grid settings unchanged

- **WHEN** a document with a drawing grid is snapped, saved, and opened again
- **THEN** the drawing grid settings in `settings.xml` are the same as before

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

### Requirement: The snap result reports its guides

For each snapped axis, the result SHALL give one guide with its axis, its position in page points, the span it covers, and the target kind (`line`, `object`, `page`, or `grid`).

#### Scenario: A guide for an object snap spans both boxes

- **WHEN** a box snaps to the left edge of another box
- **THEN** the result has a vertical guide at that edge from the top of the higher box to the bottom of the lower box, with kind `object`

#### Scenario: A guide for a page snap spans the page

- **WHEN** a box snaps to the page center
- **THEN** the result has a guide at the page center across the page, with kind `page`

### Requirement: Ties between targets resolve in a fixed order

When two targets are at the same distance, the editor SHALL prefer `object`, then `line`, then `page`, then `grid`. The result SHALL be the same for the same input.

#### Scenario: An object wins a tie with the grid

- **WHEN** an edge is at the same distance from another box edge and from a grid point
- **THEN** the box snaps to the other box edge and the guide kind is `object`

### Requirement: The host can turn each target kind off

The snap options SHALL turn `lines`, `objects`, `page`, the drawing grid, and the column grid on and off. With every kind off, or with snapping bypassed, the box SHALL not move and the result SHALL have no guides.

#### Scenario: Alt bypass

- **WHEN** the host snaps with the bypass flag that a held Alt key sets
- **THEN** the snapped box is equal to the input box and there are no guides

#### Scenario: Only grid snapping

- **WHEN** only the column grid is on
- **THEN** the box snaps only to column grid points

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
