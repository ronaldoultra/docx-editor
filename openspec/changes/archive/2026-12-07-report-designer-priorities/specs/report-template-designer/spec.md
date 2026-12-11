# Spec Delta

## ADDED Requirements

### Requirement: Validation cost

Live validation after an edit SHALL give the same problems as a validation of the whole revision from the start. On the reference machine of the validation benchmark, after one text edit, validation SHALL take at most 50 ms (median) on the 15-page report and at most 100 ms (median) on the 300-page report.

#### Scenario: Same result as a full validation

- **WHEN** the person edits one paragraph and live validation runs
- **THEN** its problems equal the problems of `validateTemplatePackage` over the same revision

#### Scenario: Large template budget

- **WHEN** the validation benchmark runs with 4,100 sales on 300 pages
- **THEN** the median time of validation after an edit is at most 100 ms

### Requirement: Marker walk shared for each revision

The marker outline and live validation SHALL read the markers of one revision from one walk. A part that an edit did not change SHALL NOT be walked again for its markers or its fonts.

#### Scenario: Edit in the body

- **WHEN** the person types in the body, and the template has a header and a footer with markers
- **THEN** the next outline and validation do not walk the header and footer parts again

### Requirement: Insert a list table

The designer SHALL insert a list table at a collapsed caret from a list path and one or more columns. Each column SHALL have a header label and a field path of the list item. The table SHALL have one header row marked to repeat on each page, and one row band `dx:list` with one `dx:field` marker for each column. The insert SHALL be one undo step.

#### Scenario: Sales table

- **WHEN** the person inserts a list table for `vendas` with the columns `NOTA` ("Nota") and `TOTAL` ("Total")
- **THEN** the document holds a two-column table whose first row shows "Nota" and "Total" and repeats on each page
- **AND** its second row is a `dx:list:vendas` row band that holds `dx:field:NOTA` and `dx:field:TOTAL`
- **AND** one undo removes the whole table

#### Scenario: Table inside a list

- **WHEN** the caret is in the `dias` band and the person inserts a list table for `dias.vendas`
- **THEN** the row band carries the tag `dx:list:vendas`, relative to the scope at the caret

### Requirement: List table refusals

The list table action SHALL refuse a path that is not a list, a column path that is not in the scope of the list item, a selection that is not collapsed, and a caret in a part that cannot hold a table. A refusal SHALL change nothing and SHALL give a code and a reason.

#### Scenario: Not a list

- **WHEN** the person inserts a list table for `empresa`, which is text
- **THEN** the action returns the code `not-a-list`, and the document does not change

### Requirement: List table totals row

When the person asks for a totals row, the table SHALL get one more row after the row band, outside it. That row SHALL hold a `dx:sum` marker in each chosen numeric column and the label "Total" in the first column that has no sum.

#### Scenario: Totals row

- **WHEN** the person inserts the sales table with a totals row and chooses `TOTAL` as a sum column
- **THEN** the third row holds "Total" in the `NOTA` column and `dx:sum:vendas.TOTAL` in the `TOTAL` column

### Requirement: Insert an aggregate marker

The designer SHALL insert a `sum`, `count`, `avg`, `min`, or `max` marker for a catalog path at a collapsed caret, with the lock and caret rules of a field marker. It SHALL refuse a path that reaches no list with `aggregate-without-list`, and a numeric aggregate of a path whose catalog type is not `number` or `currency` with `aggregate-type`.

#### Scenario: Day total

- **WHEN** the caret is in the `dias` band, after the sales table, and the person inserts a `sum` of `dias.vendas.TOTAL`
- **THEN** a `dx:sum:vendas.TOTAL` control sits at the caret

### Requirement: Insert a system field

The designer SHALL insert the issue time as a `dx:sys:now` control at a collapsed caret in any story. It SHALL insert the page number and the total page count as Word `PAGE` and `NUMPAGES` fields at a collapsed caret in a header or a footer, and SHALL refuse them in the body with `not-in-header-footer`.

#### Scenario: Footer page count

- **WHEN** the caret is in the footer and the person inserts the total page count
- **THEN** the footer holds a `NUMPAGES` field, which design view shows with the current page count

#### Scenario: Page number in the body

- **WHEN** the caret is in the body and the person inserts the page number
- **THEN** the action returns the code `not-in-header-footer`, and the document does not change

### Requirement: Change a condition

`retagTemplateMarker` SHALL set or remove the comparison of an `if` or `unless` marker. A comparison that does not parse SHALL be refused with `invalid-comparison`, and the marker SHALL not change.

#### Scenario: Add a threshold

- **WHEN** the person changes the `dx:if:valor` marker to the operator `<` and the literal `0`
- **THEN** the marker tag becomes `dx:if:valor<0`

### Requirement: Design view labels of new markers

Design view SHALL label an aggregate marker with its kind and path, such as `Σ vendas.TOTAL` for a sum, a condition with its comparison, and the issue time marker with a translated name.

#### Scenario: Comparison label

- **WHEN** design view shows a `dx:if:valor<0` control
- **THEN** its label shows `valor < 0`
