# Spec Delta

## ADDED Requirements

### Requirement: Grid toggle

The component SHALL give a **Grid** toggle next to the **Design** / **Preview** switch, with its pressed state exposed to assistive technology. The grid SHALL show by default. The host SHALL be able to read and set the state through a two-way input. The grid SHALL show only in design view. Preview SHALL show no grid, and a return to design view SHALL show it again when the toggle is on.

#### Scenario: Hide the grid

- **WHEN** the person turns the toggle off
- **THEN** the grid lines go away, the host input reads `false`, and the document does not change

#### Scenario: No grid in preview

- **WHEN** the person opens the preview with the grid on
- **THEN** the filled report shows no grid lines

### Requirement: Shown grid and snapping

The shown grid SHALL be the column grid of the `snap` input. When that input sets none, it SHALL be a grid of 12 columns, a 12 pt gutter, and an 18 pt row pitch. While the grid shows, floating boxes and text block drops SHALL snap to the shown grid. While it is hidden, snapping SHALL use the `snap` input as the host gave it. With `snap` set to `false`, the component SHALL show no grid, and the toggle SHALL be disabled.

#### Scenario: Default grid

- **WHEN** the designer opens a template, and the host sets no column grid
- **THEN** design view shows a grid of 12 columns with row lines, and the toggle is pressed

#### Scenario: A box snaps to the shown grid

- **WHEN** the person moves a floating image near the start of a grid column
- **THEN** the image snaps to that column start, and a `grid` guide shows

#### Scenario: Snapping off

- **WHEN** the host sets `snap` to `false`
- **THEN** design view shows no grid, and the toggle is disabled
