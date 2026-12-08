# Spec Delta

## ADDED Requirements

### Requirement: Show the design grid

The designer SHALL show a given column grid on the pages of the current surface, and SHALL hide it when given none. Showing or hiding the grid SHALL change neither the document, nor the selection, nor the undo history. A surface that the editor mounts later SHALL start with no grid shown. With no mounted surface, the call SHALL report that nothing changed.

#### Scenario: Show and hide

- **WHEN** the host shows a grid of 12 columns, then hides it
- **THEN** the pages show the grid lines, then show none, and undo has no step for either change

#### Scenario: No surface

- **WHEN** the host shows a grid before a document is open
- **THEN** the call reports that nothing changed
