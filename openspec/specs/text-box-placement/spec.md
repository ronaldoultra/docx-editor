# text-box-placement Specification

## Purpose

Lets a host know where a new text box will land before the insert, and lets the host put the box at an exact position anchored to the margin, so a box on a built page keeps its place.

## Requirements

### Requirement: The editor gives the planned text box at a client point

A query SHALL return the box that `insertTextBox` with `at` makes at a client point: the page index and the left, top, width, and height in page points. It SHALL return `null` where `insertTextBox` with `at` refuses. The query SHALL not change the document or the selection.

#### Scenario: Planned box over a body paragraph

- **WHEN** the host queries the planned text box at a point over a body paragraph
- **THEN** the result gives the page index and the box that the insert makes at that point
- **AND** the document revision and the selection do not change

#### Scenario: Planned box outside body text

- **WHEN** the host queries at a point in a table, a header, or outside the pages
- **THEN** the result is `null`

### Requirement: insertTextBox places a box at an exact margin-relative position

`insertTextBox` SHALL accept an optional position with `at`: the left and top of the box in points from the margin box of the page under `at`. With it, the box SHALL anchor with `relativeFrom="margin"` on both axes at those offsets, with no alignment to a line. The box SHALL stay on the page. The insert SHALL be one undo step.

#### Scenario: Exact position

- **WHEN** the host runs `insertTextBox` with `at` and a position of left 144 pt and top 90 pt
- **THEN** the new drawing has `wp:positionH relativeFrom="margin"` with an offset of 144 pt and `wp:positionV relativeFrom="margin"` with an offset of 90 pt
- **AND** one undo removes the box

#### Scenario: The box keeps its place when text changes

- **GIVEN** a box inserted with a position
- **WHEN** you add a paragraph above the anchor paragraph on the same page
- **THEN** the box stays at the same place on the page

#### Scenario: A position off the page is clamped

- **WHEN** the position puts part of the box outside the page
- **THEN** the box is moved inside the page

#### Scenario: A position without a point is refused

- **WHEN** the host runs `insertTextBox` with a position and without `at`
- **THEN** the command is refused with `invalidArgs` and the document does not change

#### Scenario: Position values that are not finite are refused

- **WHEN** the position has a value that is `NaN` or infinite
- **THEN** the command is refused with `invalidArgs` and the document does not change

### Requirement: Word reopens a placed box at the same place

A box placed with a position SHALL keep the same position after save and reopen, in this editor and in Word.

#### Scenario: Save and reopen

- **WHEN** you save a document with a placed box and open it again
- **THEN** the box is at the same page position
