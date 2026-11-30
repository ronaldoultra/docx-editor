# document-brand Specification

## Purpose

Lets a host apply the visual identity of a client to a document in one undoable step: theme colors and fonts, default and heading styles, and a header and footer with a logo, saved as standard OOXML that Word opens the same way.

## Requirements

### Requirement: Apply a brand as one undo unit

The engine SHALL accept an `applyBrand` command with a brand standard. It SHALL write the theme, the styles, and the header and footer content of the brand in one transaction. One undo SHALL restore the package that was there before the command.

#### Scenario: A brand applies to a blank document

- **GIVEN** a document from `blankDocumentBytes()`
- **WHEN** the host runs `applyBrand` with a brand that sets colors, fonts, a logo, a header, and a footer
- **THEN** the command returns `{ ok: true, changed: true }`
- **AND** each page shows the logo and the header text, and the footer text

#### Scenario: One undo removes the whole brand

- **GIVEN** a document after a successful `applyBrand`
- **WHEN** the user runs undo one time
- **THEN** the theme, the styles, the header, and the footer are the same as before the command

### Requirement: Brand colors and fonts in the theme and styles

The brand colors SHALL go into the theme color scheme, and the brand fonts into the theme font scheme. The engine SHALL create the theme part when the package has none. The body font SHALL go into the default run fonts. The heading font and primary color SHALL go into the `Title`, `Heading1`, `Heading2`, and `Heading3` styles, and the hyperlink color into the `Hyperlink` style.

#### Scenario: Body text and headings take the brand fonts and colors

- **GIVEN** a brand with `fonts.body: 'Arial'`, `fonts.headings: 'Cambria'`, and `colors.primary: '1F3A5F'`
- **WHEN** the brand applies to a blank document
- **THEN** a body paragraph paints in Arial
- **AND** a `Heading1` paragraph paints in Cambria with the color `#1F3A5F`

#### Scenario: The theme part is created and saved

- **GIVEN** a document without `word/theme/theme1.xml`
- **WHEN** the brand applies and the document is saved and opened again
- **THEN** the package has a theme part with `accent1` equal to the primary color
- **AND** the document color picker lists the brand colors

### Requirement: Brand content in the header and footer

For each section, the engine SHALL put the brand header and footer content into the `default` header and footer, and create them when they are missing. The content SHALL be in one block content control with the tag `docx-brand:<id>`, at the start of the header and at the end of the footer. Other content in the header and footer SHALL stay.

#### Scenario: User header content stays

- **GIVEN** a document whose default header contains the paragraph `Confidencial`
- **WHEN** a brand with a header applies
- **THEN** the header shows the brand content first and then `Confidencial`

#### Scenario: A page number field in the footer

- **GIVEN** a brand footer with `pageNumber: 'page-of-pages'`
- **WHEN** the brand applies to a document with three pages
- **THEN** the footer of the second page shows `2` and `3` in the page number field and the page count field

### Requirement: Brand logo as a picture

When the brand has a logo, the engine SHALL add the image as a media part of the header and show it at the brand size and placement (`header-left`, `header-center`, or `header-right`) with its alternative text.

#### Scenario: The logo appears at its placement

- **GIVEN** a brand with a PNG logo of 120 pt by 40 pt and `placement: 'header-right'`
- **WHEN** the brand applies
- **THEN** the header shows the picture at 120 pt by 40 pt, right-aligned
- **AND** the saved package holds the picture as one media part, with a relationship from each header that shows it

### Requirement: Replace and remove a brand

A new brand SHALL replace only the content of the brand content controls. `applyBrand` with `null` SHALL remove the brand content controls and keep the theme and the styles.

#### Scenario: Brand B replaces brand A

- **GIVEN** a document with brand A applied and a user paragraph in the header
- **WHEN** the host applies brand B
- **THEN** the header shows the content of brand B and the user paragraph
- **AND** no content of brand A remains in a header or footer

#### Scenario: Remove the brand

- **GIVEN** a document with a brand applied
- **WHEN** the host runs `applyBrand` with `null`
- **THEN** no content control with a `docx-brand:` tag remains
- **AND** the theme colors and fonts stay

### Requirement: Locked brand content

The brand content controls SHALL be locked against edits and deletion by default. A brand with `locked: false` SHALL write content controls that the user can edit.

#### Scenario: The user cannot change locked brand text

- **GIVEN** a document with a brand applied and the default lock
- **WHEN** the user edits the header and types in the brand text
- **THEN** the brand text does not change

### Requirement: Brand values that are not valid

The engine SHALL refuse a brand with a typed `invalidArgs` result and change nothing when a color is not six hexadecimal digits, a font name is empty or has control characters, the logo is not a PNG or JPEG by its magic bytes, the logo is larger than 2 MB, or a size is not a finite positive number. A logo size SHALL be clamped to the page content width.

#### Scenario: A bad color refuses the brand

- **GIVEN** a brand with `colors.primary: 'red; }'`
- **WHEN** the host runs `applyBrand`
- **THEN** the command returns `{ ok: false, code: 'invalidArgs' }`
- **AND** the document does not change

#### Scenario: A logo that is not an image refuses the brand

- **GIVEN** a brand whose logo bytes start with `<svg`
- **WHEN** the host runs `applyBrand`
- **THEN** the command returns `{ ok: false, code: 'invalidArgs' }`

### Requirement: Brand round trip

A document with a brand SHALL keep the brand after save and open: the same `semanticDigest`, the same theme, styles, header, footer, and logo. Word SHALL open the saved file without a repair prompt.

#### Scenario: Save and open keep the brand

- **GIVEN** a document with a brand applied
- **WHEN** the document is saved and opened again
- **THEN** the `semanticDigest` of the two documents is the same
- **AND** the brand can be replaced again, because the content control tags stay
