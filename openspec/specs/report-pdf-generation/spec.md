# report-pdf-generation Specification

## Purpose
Defines how a filled report becomes a PDF that matches its DOCX layout, with the right fonts, and how a host generates it without blocking its UI thread.

## Requirements

### Requirement: Filled report exports to PDF

A filled report SHALL export to PDF through `exportPdf` with the same pagination as the engine layout of the filled DOCX. The PDF SHALL NOT show content control chrome, placeholder prompt text, or `dx:` tags.

#### Scenario: Sales report to PDF

- **WHEN** a host fills the sales by date template and passes the bytes to `exportPdf`
- **THEN** the PDF has the same page count as the engine layout of the filled DOCX
- **AND** no page shows a content control border or a `dx:` tag

### Requirement: Fonts for report PDF

The PDF SHALL use the faces that the host passes in the `fonts` option for the fonts that the template names. When a template font has no face, the export SHALL use a substitute and report a warning that names the font. `validateTemplate` SHALL list the template fonts, so a developer can ship the faces with the template.

#### Scenario: Font shipped with the template

- **WHEN** the template uses `Calibri` and the host passes the `@docx-editor.dev/core/fonts` substitute faces
- **THEN** the PDF embeds the substitute face and reports no font warning

#### Scenario: Font not shipped

- **WHEN** the template uses `Gotham` and the host passes no face for it
- **THEN** the PDF uses a substitute face
- **AND** the export warnings name `Gotham`

### Requirement: Generation off the UI thread

`fillTemplate`, `validateTemplate`, and `exportPdf` SHALL run inside a dedicated Web Worker with no DOM. Their inputs and outputs SHALL be structured-clone values, so a host can pass the template, the data, and the font bytes to the worker and receive the PDF bytes.

#### Scenario: Report in a Web Worker

- **WHEN** a host posts a template, data with 5,000 products, and font bytes to a Web Worker that calls `fillTemplate` and then `exportPdf`
- **THEN** the worker returns PDF bytes and the warnings
- **AND** the host UI thread runs no layout work for the report

### Requirement: Cancel a report

`fillTemplate` SHALL accept an `AbortSignal` in its options, as `exportPdf` does. An aborted fill SHALL stop and reject with an abort error, and SHALL return no bytes.

#### Scenario: User cancels a large report

- **WHEN** the signal aborts while fill repeats a list of 5,000 products
- **THEN** `fillTemplate` rejects with an abort error
