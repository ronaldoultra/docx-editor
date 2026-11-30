# angular-client-brand Specification

## Purpose

Lets an Angular host give `<docx-editor>` a list of client brand standards, as it gives keywords and text blocks, so the editor applies the selected standard automatically and the user can pick another one.

## Requirements

### Requirement: `brand` input on `<docx-editor>`

`<docx-editor>` SHALL accept a `brand` input with a `DocxBrand`, a `DocxBrand[]`, a `DocxEditorBrandOptions` object, or `false`. A single brand or a one-item list SHALL be the active brand. A change of the input SHALL not create a new engine.

#### Scenario: One brand applies to a new document

- **GIVEN** `<docx-editor [document]="blank" [brand]="auroraBrand" />`
- **WHEN** the editor opens the document
- **THEN** the header shows the Aurora logo and the body text uses the Aurora body font

#### Scenario: No brand input

- **GIVEN** `<docx-editor [document]="bytes" />` without `brand`
- **WHEN** the editor opens the document
- **THEN** the document does not change and no brand control renders

### Requirement: Apply policy

`DocxEditorBrandOptions.apply` SHALL set when the active brand applies automatically. `'blank'` (the default) SHALL apply it to a document that has no brand content control. `'open'` SHALL apply it to each document that opens. `'manual'` SHALL apply it only on a picker choice or an `applyBrand` call.

#### Scenario: `'blank'` keeps the brand of an opened document

- **GIVEN** `apply: 'blank'`, active brand B, and a document that already has brand A
- **WHEN** the editor opens the document
- **THEN** the document keeps brand A

#### Scenario: `'open'` replaces the brand of an opened document

- **GIVEN** `apply: 'open'`, active brand B, and a document that already has brand A
- **WHEN** the editor opens the document
- **THEN** the document shows brand B

#### Scenario: `'manual'` does not apply automatically

- **GIVEN** `apply: 'manual'` and an active brand
- **WHEN** the editor opens a blank document
- **THEN** the document does not change

#### Scenario: The automatic apply is not an undo step

- **GIVEN** `apply: 'blank'` and a blank document
- **WHEN** the editor opens it and applies the brand
- **THEN** undo is not available and the `change` output does not emit for the brand

### Requirement: Change the active brand

A change of `active` on an open document SHALL apply the new brand as one undo step, unless `apply` is `'manual'`. `active: null` SHALL remove the brand content.

#### Scenario: The host switches the client

- **GIVEN** an open document with brand A and `active: 'a'`
- **WHEN** the host sets `active: 'b'`
- **THEN** the document shows brand B and the editor emits `brandApply` with `{ id: 'b', ok: true }`
- **AND** one undo shows brand A again

### Requirement: Brand picker control

With `picker: true` and two or more brands, the chrome SHALL show a brand control that lists **None** and each brand name as text. A choice SHALL apply the brand as one undo step and emit `brandActiveChange`. A controlled `active` SHALL only emit the choice.

#### Scenario: The user picks a client

- **GIVEN** `{ brands: [a, b, c], picker: true }`
- **WHEN** the user picks the name of brand C in the brand control
- **THEN** the document shows brand C and the editor emits `brandActiveChange('c')`

#### Scenario: The control is disabled in read-only mode

- **GIVEN** `mode="view"`
- **WHEN** the chrome renders
- **THEN** the brand control is disabled with the engine reason

### Requirement: `applyBrand` method and failure report

`DocxEditorComponent` SHALL expose `applyBrand(id: string | null)`. It SHALL return the engine result and emit `brandApply`. An unknown id or a refused brand SHALL leave the document unchanged and report the reason.

#### Scenario: An unknown id

- **GIVEN** brands `a` and `b`
- **WHEN** the host calls `applyBrand('x')`
- **THEN** the method returns `{ ok: false, code: 'notFound' }` and the document does not change

### Requirement: Brand colors in other controls

When a brand is active, the text block box style controls SHALL list the brand colors first. The keywords pane SHALL list the placeholders that it finds in brand header and footer text.

#### Scenario: A brand placeholder in the keywords pane

- **GIVEN** a brand whose footer text is `Paciente: {{ paciente }}`
- **WHEN** the brand applies and the user opens the keywords pane
- **THEN** the pane lists the key `paciente`

### Requirement: Three standards in the Angular example

The Angular example SHALL define three fictional client standards with different logos, colors, fonts, headers, and footers, and a **Cliente** select with **Nenhum** and the three names. **Novo documento** SHALL open with the selected standard.

#### Scenario: The example switches the client

- **GIVEN** the Angular example with a new document and the standard Clínica Aurora
- **WHEN** the user selects Construtora Horizonte in **Cliente**
- **THEN** the header shows the Horizonte logo on the right and the body text uses the Horizonte fonts
- **AND** **Salvar** downloads a file that opens again with the same standard
