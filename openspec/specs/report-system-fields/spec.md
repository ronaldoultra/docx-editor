# report-system-fields Specification

## Purpose
Gives a report template the values that do not come from the host data: the time of the fill, the page number, and the total page count, so every report header and footer can show them.

## Requirements

### Requirement: Issue time marker

The tag grammar SHALL accept the kind `sys` with the name `now`: `dx:sys:now`. Its control levels SHALL be the levels of `dx:field`. A `sys` tag with any other name SHALL produce the error `unknown-system-field`. A `sys` name SHALL NOT resolve against the data, so a data key `now` does not change it.

#### Scenario: Valid issue time marker

- **WHEN** an inline plain text control carries the tag `dx:sys:now`
- **THEN** validation reports a `sys` marker with the name `now`

#### Scenario: Unknown name

- **WHEN** a control carries the tag `dx:sys:user`
- **THEN** validation reports the error `unknown-system-field`

### Requirement: Issue time value

Fill SHALL take the option `issuedAt`, an ISO 8601 local date and time. Without it, fill SHALL use the local date and time of the machine when the fill starts. Every `dx:sys:now` control of one fill SHALL show the same value. An `issuedAt` that is not a valid ISO 8601 date and time SHALL return a rejection with the code `invalid-option`.

#### Scenario: Value from the host

- **WHEN** a template with two `dx:sys:now` controls fills with `issuedAt` `2026-12-04T13:22:00`
- **THEN** both controls show `04/12/2026 13:22`

#### Scenario: Invalid option

- **WHEN** a template fills with `issuedAt` `yesterday`
- **THEN** fill returns a rejection with the code `invalid-option` and no bytes

### Requirement: Issue time format

The schema key `@now` SHALL give the format of `dx:sys:now`. Its type SHALL be `date`; any other type SHALL produce the error `system-field-type`. Without the key, the pattern SHALL be `dd/MM/yyyy HH:mm`. The data path grammar SHALL NOT accept `@`, so the key cannot match a data field.

#### Scenario: Custom pattern

- **WHEN** the schema declares `@now` as `date` with the pattern `yyyy-MM-dd`, and `issuedAt` is `2026-12-04T13:22:00`
- **THEN** the `dx:sys:now` control shows `2026-12-04`

#### Scenario: Wrong type

- **WHEN** the schema declares `@now` as `number`
- **THEN** validation reports the error `system-field-type`

### Requirement: Page fields survive the fill

Fill SHALL keep each `PAGE`, `NUMPAGES`, and `SECTIONPAGES` field of every story as it is, outside and inside list prototypes. Layout, PDF output, and Word SHALL then show the page values of the filled document.

#### Scenario: Page X of Y in the footer

- **WHEN** a footer holds the text "Page ", a `PAGE` field, " of ", and a `NUMPAGES` field, and the filled report has 3 pages
- **THEN** the footer of page 2 shows "Page 2 of 3" in the editor and in the PDF

#### Scenario: Page field in a list item

- **WHEN** a list prototype holds a `PAGE` field and the list has 3 items
- **THEN** each filled item holds a `PAGE` field
