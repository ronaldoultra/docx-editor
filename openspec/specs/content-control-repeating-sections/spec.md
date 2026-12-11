# content-control-repeating-sections Specification

## Purpose
Lets the engine read, edit, and save Word repeating section content controls, so a block or a table row can repeat once for each item while the file stays valid in Word.

## Requirements

### Requirement: Typed repeating section controls

The engine SHALL type a content control whose `w:sdtPr` holds `w15:repeatingSection` as a repeating section, at block level and at row level. Each direct child control whose `w:sdtPr` holds `w15:repeatingSectionItem` SHALL be typed as one item of that section.

#### Scenario: Row-level repeating section opens typed

- **WHEN** a document opens with a table row wrapped in a `w15:repeatingSection` control that holds one `w15:repeatingSectionItem` control
- **THEN** the content control summary reports the type `repeatingSection` and one item
- **AND** the table lays out and paints the row as it did before the change

#### Scenario: Item of several rows

- **WHEN** a row-level repeating section item wraps three table rows
- **THEN** the summary reports one item
- **AND** `addRepeatingSectionItem` adds three rows

#### Scenario: Unknown children stay lossless

- **WHEN** a repeating section `w:sdtPr` holds an element that the engine does not model
- **THEN** the element round-trips in its position
- **AND** `canonicalOoxmlFingerprint` and the save/reopen `semanticDigest` match the source

### Requirement: Add a repeating section item

`addRepeatingSectionItem` SHALL insert a copy of an existing item at the given index, or after the last item when no index is given. The copy SHALL be taken from the item before the index, or from the first item when the index is 0. The operation SHALL be one undo step.

#### Scenario: Add an item at the end

- **WHEN** `addRepeatingSectionItem` runs with no index on a section that holds 2 items
- **THEN** the section holds 3 items
- **AND** the third item has the same content and formatting as the second item

#### Scenario: Undo removes the added item

- **WHEN** the user undoes an `addRepeatingSectionItem`
- **THEN** the section holds the items it held before the operation

### Requirement: Clones receive fresh identities

Content copied by `addRepeatingSectionItem` SHALL receive identities that no other node in the package holds: `w14:paraId` and `w14:textId`, the `w:id` of each content control, and the `w:id` of each bookmark start and end. A copied bookmark SHALL be dropped, because Word requires bookmark names to be unique.

#### Scenario: No duplicate identities after clone

- **WHEN** an item holding two paragraphs, a nested content control, and a bookmark is copied
- **THEN** every `w14:paraId` and every content control `w:id` in the package is unique
- **AND** the copy holds no bookmark
- **AND** the saved file opens in Word without a repair prompt

### Requirement: Refuse content that a clone cannot copy safely

`addRepeatingSectionItem` SHALL refuse with `unsupported` when the item to copy holds a footnote or endnote reference, a comment range or reference, or a table cell with `w:vMerge` that continues outside the item.

#### Scenario: Item with a footnote reference

- **WHEN** `addRepeatingSectionItem` targets a section whose item holds a footnote reference
- **THEN** the operation returns `unsupported`
- **AND** the document does not change

### Requirement: Remove a repeating section item

`removeRepeatingSectionItem` SHALL remove the item at the given index as one undo step. It SHALL refuse with `invalidArgs` when the index is outside the item range, and with `locked` when a lock on the section or the item forbids the removal.

#### Scenario: Remove the second of three items

- **WHEN** `removeRepeatingSectionItem` runs with index 1 on a section that holds 3 items
- **THEN** the section holds 2 items, the first and the third

#### Scenario: Index outside the range

- **WHEN** `removeRepeatingSectionItem` runs with index 5 on a section that holds 2 items
- **THEN** the operation returns `invalidArgs`

### Requirement: Locks apply to repeating sections

Repeating section operations SHALL follow the content control lock union. A section or ancestor with `contentLocked` or `sdtContentLocked` SHALL refuse both operations with `locked`.

#### Scenario: Content-locked section

- **WHEN** `addRepeatingSectionItem` targets a section with `w:lock` set to `contentLocked`
- **THEN** the operation returns `locked`
- **AND** the document does not change
