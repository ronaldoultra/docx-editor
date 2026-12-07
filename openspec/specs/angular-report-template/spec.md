# angular-report-template Specification

## Purpose
Defines how the Angular `<docx-editor>` component fills a report template from data that the host loads through its own API, and how the user edits and exports the filled report.

## Requirements

### Requirement: Fill a report from component inputs

`<docx-editor>` SHALL accept the inputs `template`, `reportData`, `reportSchema`, and `reportOptions`. When `template` and `reportData` are set, the component SHALL fill the template with the same rules as `fillTemplate` and SHALL open the filled report. When `template` is set, the component SHALL ignore `document`. The component SHALL NOT fetch data.

#### Scenario: Sales report from API data

- **WHEN** a host sets `template` to the sales by date template and `reportData` to 2 dates with 4 and 5 sales
- **THEN** the component shows each date with its sale rows and its footer totals
- **AND** `reportFilled` emits once with the fill warnings

#### Scenario: Template with no data yet

- **WHEN** a host sets `template` and leaves `reportData` unset
- **THEN** the component shows its loading state and does not fill

#### Scenario: Template and document both set

- **WHEN** a host sets `template`, `reportData`, and `document`
- **THEN** the component shows the filled report, not `document`

### Requirement: Filled report is editable

The filled report SHALL open as an ordinary document in `edit` mode unless the host sets another mode. With the default options, it SHALL hold no `dx:` marker and no keyword text for which the data had a value. Undo SHALL start empty after a fill.

#### Scenario: User edits the filled report

- **WHEN** the user types a note below the product table of a filled report
- **THEN** the note appears in the document
- **AND** one undo removes the note and keeps the filled content

### Requirement: New data fills the report again

A new reference for `template`, `reportData`, `reportSchema`, or `reportOptions` SHALL start a new fill that replaces the open document. Edits and undo history of the previous report SHALL be lost. A new fill SHALL abort a fill that is still running, and only the latest result SHALL open.

#### Scenario: Host sends new data

- **WHEN** the user edits a filled report and the host then sets a new `reportData`
- **THEN** the component shows the report for the new data without the edits

#### Scenario: Two fills close together

- **WHEN** the host sets `reportData` twice before the first fill ends
- **THEN** the first fill aborts
- **AND** the component shows the report for the second data only

### Requirement: Fill failure

When a fill rejects, the component SHALL emit `reportFailed` with the typed rejection and SHALL show its open-failure state with a translated message. It SHALL NOT show a partial report.

#### Scenario: Strict fill with a missing value

- **WHEN** `reportOptions` sets `strict: true` and the data has no `customer.phone`
- **THEN** `reportFailed` emits the rejection with the code `missing-value`
- **AND** the component shows the open-failure state

### Requirement: Report output

The filled report SHALL download as DOCX through `save()` and as PDF through the existing PDF export of the component. Both outputs SHALL include the edits of the user.

#### Scenario: PDF after an edit

- **WHEN** the user edits a filled report and exports PDF
- **THEN** the PDF shows the filled data and the edit

#### Scenario: DOCX after an edit

- **WHEN** the host calls `save()` after the user edits a filled report
- **THEN** the DOCX bytes reopen with the filled data and the edit

### Requirement: Replaceable report filler

The component SHALL fill through a filler that a host can replace with `provideDocxReportFiller()`. The default filler SHALL load the template engine only when `template` is first set. A host filler MAY run the fill in a Web Worker.

#### Scenario: Fill in a Web Worker

- **WHEN** a host provides a filler that posts the template and data to a Web Worker
- **THEN** the component shows the report that the worker returns
- **AND** the main thread runs no fill work

#### Scenario: Host without reports

- **WHEN** a host never sets `template`
- **THEN** the component does not load the template engine

### Requirement: Zone behavior

The component SHALL run the fill outside the Angular zone and SHALL emit `reportFilled` and `reportFailed` inside the zone. Fill SHALL work with and without zone.js.

#### Scenario: Zoneless host

- **WHEN** a zoneless host sets `template` and `reportData`
- **THEN** the component shows the filled report and `reportFilled` emits
