# Spec Delta

## ADDED Requirements

### Requirement: Insert list table dialog

The **Insert list table** dialog SHALL list the lists in scope at the caret. For the chosen list, it SHALL list the item fields in scope, each with a check box, a header label that defaults to the field name, and an order. It SHALL offer a totals row with a sum check box for each `number` or `currency` column. **Insert** SHALL run the list table action of the designer and SHALL show its refusal reason when it refuses.

#### Scenario: Insert from the dialog

- **WHEN** the person opens the dialog in the root scope, chooses `vendas`, checks `NOTA` and `TOTAL`, and selects **Insert**
- **THEN** the dialog closes, the list table sits at the caret, and focus returns to the document

#### Scenario: Keyboard use

- **WHEN** the person uses only the keyboard in the dialog
- **THEN** the person can choose the list, check and order the columns, and insert the table

### Requirement: Aggregates in the fields pane

The **Fields** pane SHALL offer **Sum**, **Average**, **Minimum**, and **Maximum** for each `number` or `currency` field below a list, and **Count** for each list. Activating one SHALL insert the aggregate marker at the caret.

#### Scenario: Count of sales

- **WHEN** the caret is in the root scope and the person activates **Count** on `vendas`
- **THEN** a `dx:count:vendas` control sits at the caret

### Requirement: System group in the fields pane

The **Fields** pane SHALL show a **System** group with **Page number**, **Total pages**, and **Issue time**. **Issue time** SHALL be available in every scope and every story. **Page number** and **Total pages** SHALL be available only in a header or a footer, and SHALL show the reason elsewhere. Activating an available entry SHALL insert the system field at the caret.

#### Scenario: Issue time in the header

- **WHEN** the caret is in the header and the person activates **Issue time**
- **THEN** a `dx:sys:now` control sits at the caret

#### Scenario: Page number in the body

- **WHEN** the caret is in the body
- **THEN** **Page number** is unavailable, with the reason that page fields go in a header or a footer

### Requirement: Inspector for conditions and aggregates

For an `if` or `unless` marker, the marker inspector SHALL edit the operator, with "is true" as the truthy test, and the literal. For an aggregate marker, it SHALL edit the aggregate kind. For `dx:sys:now`, it SHALL edit the date pattern of the `@now` schema key. An invalid literal SHALL show the reason and SHALL NOT change the marker.

#### Scenario: Threshold from the inspector

- **WHEN** the caret is in a `dx:if:valor` marker and the person chooses `<` and types `0`
- **THEN** the marker tag becomes `dx:if:valor<0`

#### Scenario: Unclosed string

- **WHEN** the person types the string literal `"ABERTA` without the closing quote
- **THEN** the inspector shows the `invalid-comparison` reason, and the marker does not change

## MODIFIED Requirements

### Requirement: Report chrome slots

The chrome registry SHALL hold a `report` group with the slots `report.insertField`, `report.insertListTable`, `report.wrapList`, `report.wrapCondition`, `report.wrapImage`, and `report.preview`. Their enabled state SHALL come from `toolbarCommandState`, with a reason when disabled. The slots SHALL be disabled outside a designer.

#### Scenario: Wrap list disabled for a text selection

- **WHEN** the selection is inside one paragraph
- **THEN** `report.wrapList` is disabled with the reason that a list needs blocks or rows

#### Scenario: Insert list table disabled for a range

- **WHEN** the selection is not collapsed
- **THEN** `report.insertListTable` is disabled with the reason that a table goes at the caret
