# Spec Delta

## MODIFIED Requirements

### Requirement: Review chrome

The adapter SHALL provide suggesting mode, review author styles, revision markup display, the review gutter, the review pane, and the Add comment control.

#### Scenario: Suggest an edit

- **WHEN** the editor is in suggesting mode and the user types a word
- **THEN** the word appears as a tracked insertion with the author's style

#### Scenario: Comment from the toolbar

- **WHEN** the review pane is mounted and the user selects text and activates Add comment
- **THEN** a comment draft opens in the review pane at the selection
