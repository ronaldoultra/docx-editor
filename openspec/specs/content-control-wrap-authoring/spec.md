# content-control-wrap-authoring Specification

## Purpose
Lets an editor or a host wrap existing content in a new content control at block, row, and picture level, so a template author can mark paragraphs, table rows, and pictures without Word.

## Requirements

### Requirement: Wrap blocks in a content control

The engine SHALL wrap one or more consecutive sibling blocks (paragraphs, tables, block-level controls) of one story in a new block-level rich text content control. The blocks, their properties, and their text SHALL stay unchanged inside the control. The edit SHALL accept an optional `tag`, `title`, and `lock`.

#### Scenario: Wrap two paragraphs

- **WHEN** a host wraps the second and third body paragraphs with the tag `dx:if:hasDiscount`
- **THEN** the body holds one block-level rich text control with that tag, and the control holds the two paragraphs with their text and formatting

#### Scenario: Wrap a paragraph and a table

- **WHEN** a host wraps a paragraph and the table that follows it
- **THEN** one block-level control holds both blocks in their order

#### Scenario: Blocks that are not siblings

- **WHEN** the range starts in a body paragraph and ends in a paragraph inside a table cell
- **THEN** the edit is refused with `not-adjacent-siblings` and the document does not change

### Requirement: Wrap table rows in a content control

The engine SHALL wrap one or more consecutive rows of one table, or of one row-level control, in a new row-level rich text content control. The rows and their cells SHALL stay unchanged. A wrapped row range MAY include rows that a row-level control already wraps only when that control is wholly inside the range.

#### Scenario: Wrap a band of three rows

- **WHEN** a host wraps rows 2 to 4 of a table with the tag `dx:list:dias`
- **THEN** the table holds one row-level control with that tag, and the control holds the three rows in order

#### Scenario: Nested band

- **WHEN** rows 2 to 6 are wrapped in a control, and a host then wraps rows 3 to 4
- **THEN** the outer control holds a nested row-level control that holds rows 3 and 4

#### Scenario: Partial overlap

- **WHEN** rows 2 to 4 are wrapped in a control, and a host wraps rows 3 to 5
- **THEN** the edit is refused with `invalidArgs` and the document does not change

### Requirement: Row wraps keep vertical merges whole

The engine SHALL refuse a row wrap when a `w:vMerge` run of cells crosses the first or the last row of the range. The refusal SHALL be `unsupported` and SHALL name the column.

#### Scenario: Merge crosses the range edge

- **WHEN** a cell in row 3 restarts a vertical merge that continues in row 4, and a host wraps rows 1 to 3
- **THEN** the edit is refused with `unsupported` and the document does not change

### Requirement: Wrap a picture in a picture control

`insertContentControl` SHALL accept the type `picture` when its range holds exactly one inline picture and no other text. The picture, its size, and its image part SHALL stay unchanged. Any other range for the type `picture` SHALL be refused with `invalidArgs`.

#### Scenario: Wrap an inline picture

- **WHEN** a host inserts a `picture` control over the range of one inline picture with the tag `dx:image:logo`
- **THEN** the paragraph holds a picture control with that tag around the same picture

#### Scenario: Picture range with text

- **WHEN** the range holds a picture and two characters of text
- **THEN** the edit is refused with `invalidArgs`

### Requirement: Wrap edits respect locks and undo

A wrap SHALL be refused with `locked` when the range is inside a control with `sdtContentLocked` or `sdtLocked` content that forbids the change. Each wrap SHALL be one undo step. Undo SHALL restore the exact tree before the wrap. A wrap SHALL be covered by the collaboration op coverage contract.

#### Scenario: Undo a row wrap

- **WHEN** a host wraps two rows and the user then undoes once
- **THEN** the table holds the same rows with no control, and `canonicalOoxmlFingerprint` matches the value before the wrap

#### Scenario: Wrap inside a locked control

- **WHEN** the blocks to wrap are inside a control with `sdtContentLocked`
- **THEN** the edit is refused with `locked`

### Requirement: Wrapped controls round-trip

A control made by a wrap SHALL save as valid OOXML with a fresh unique `w:id`. The saved document SHALL open in Word without a repair prompt, and a save and reopen SHALL keep the control, its level, its tag, and its title.

#### Scenario: Save and reopen a row control

- **WHEN** a document with a wrapped row band is saved and opened again
- **THEN** the control is a row-level rich text control with the same tag, title, and rows
