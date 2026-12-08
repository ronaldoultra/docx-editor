# Spec Delta

## ADDED Requirements

### Requirement: Host panes beside the pages

`<docx-editor>` SHALL accept a host template for a pane before the pages and one for a pane after the pages. The panes SHALL show only while `chrome` is `true`. They SHALL follow the chrome direction, so in a right-to-left interface the start pane is on the right. A pane SHALL be able to read the editor of the component that renders it.

#### Scenario: Pane after the pages

- **WHEN** a host gives a template for the pane after the pages
- **THEN** the template shows between the pages and the end edge of the workspace, and the pages, rulers, and side panes keep their places

#### Scenario: Right-to-left chrome

- **WHEN** the chrome direction is right to left and the host gives a start pane
- **THEN** the start pane shows at the right edge of the workspace

#### Scenario: No chrome

- **WHEN** `chrome` is `false`
- **THEN** neither host pane shows
