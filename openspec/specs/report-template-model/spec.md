# report-template-model Specification

## Purpose
Defines what makes a DOCX a report template: the `dx:` tag grammar on content controls, data paths, the optional template schema, and the validation that developers run before a template ships.

## Requirements

### Requirement: Template markers are tagged content controls

A template marker SHALL be a content control whose `w:tag` starts with `dx:`. The forms SHALL be `dx:field:<path>`, `dx:list:<path>`, `dx:if:<path>`, `dx:unless:<path>`, and `dx:image:<path>`. Content controls whose tag does not start with `dx:` SHALL NOT be markers. Matching of the `dx:` prefix and the kind SHALL be case-sensitive. A tag that starts with `dx:` and names no known kind SHALL produce the error `invalid-tag`.

#### Scenario: Field marker

- **WHEN** a template holds a plain text control with the tag `dx:field:customer.name`
- **THEN** validation reports a field marker with the path `customer.name`

#### Scenario: Ordinary control is ignored

- **WHEN** a template holds a dropdown control with the tag `status`
- **THEN** validation reports no marker for it

#### Scenario: Unknown marker kind

- **WHEN** a template holds a control with the tag `dx:loop:items`
- **THEN** validation reports the error `invalid-tag`

### Requirement: Marker kinds and control levels

`dx:field` SHALL be an inline or block plain text or rich text control. `dx:list` SHALL be a block-level or row-level control: either a `w15:repeatingSection` or a rich text control whose content is the repeated prototype. `dx:if` and `dx:unless` SHALL be inline, block-level, or row-level rich text controls. `dx:image` SHALL be a picture control.

#### Scenario: List on a table row

- **WHEN** a table row is wrapped in a row-level rich text control with the tag `dx:list:products`
- **THEN** validation reports a list marker whose prototype is that row

#### Scenario: Image marker on a text control

- **WHEN** a plain text control carries the tag `dx:image:product.photo`
- **THEN** validation reports the error `marker-control-mismatch`

### Requirement: Row bands

A row-level `dx:list` SHALL accept one or more consecutive rows of one table as its prototype. It SHALL accept nested row-level `dx:list`, `dx:if`, and `dx:unless` controls that wrap a subset of those rows. A vertical merge SHALL NOT cross the edge of a band.

#### Scenario: Band of rows

- **WHEN** a row-level control with the tag `dx:list:dias` wraps a date row, a row-level `dx:list:vendas` control, and a footer row
- **THEN** validation reports a list marker `dias` whose prototype is the three parts
- **AND** a nested list marker `vendas` inside it

#### Scenario: Vertical merge across a band edge

- **WHEN** a `w:vMerge` starts in the last row of a `dx:list:vendas` band and continues in the next row outside it
- **THEN** validation reports the error `unsupported-prototype-content`

### Requirement: Data path grammar

A path SHALL be one to eight segments separated by `.`. Each segment SHALL match `[A-Za-z_][A-Za-z0-9_]*`, and the whole path SHALL be 256 characters or fewer. Inside a list, a path SHALL resolve against the current item. Outside every list, and when it starts with `$.`, a path SHALL resolve against the root data object. The segments `__proto__`, `constructor`, and `prototype` SHALL be invalid.

#### Scenario: Relative path inside a list

- **WHEN** a `dx:field:price` marker sits inside `dx:list:products`
- **THEN** the field reads `price` from each item of `products`

#### Scenario: Root path inside a list

- **WHEN** a `dx:field:$.order.number` marker sits inside `dx:list:products`
- **THEN** the field reads `order.number` from the root data object

#### Scenario: Forbidden segment

- **WHEN** a marker carries the tag `dx:field:item.__proto__`
- **THEN** validation reports the error `invalid-path`

### Requirement: Template schema

A template schema SHALL be a JSON object with `version: 1`, an optional `locale` (BCP 47), and a `fields` map from a full path to a field definition. A list item field SHALL use the list path and `[]`, as in `products[].price`. A field definition SHALL hold a `type` (`text`, `number`, `currency`, `date`, `boolean`, `image`) and type-specific format options. A template without a schema SHALL treat every field as `text`.

#### Scenario: Currency field definition

- **WHEN** the schema holds `"order.total": { "type": "currency", "currency": "BRL" }`
- **THEN** validation accepts the schema

#### Scenario: Unknown type

- **WHEN** the schema holds a field with `"type": "money"`
- **THEN** validation reports the error `invalid-schema` with the path of the field

### Requirement: Validate a template

`validateTemplate` SHALL read a template, and an optional schema, without changing it. It SHALL return every marker with its kind, path, and level, every font that the template names, and a list of problems. Each problem SHALL have a code, a severity (`error` or `warning`), and the marker or schema path it concerns.

#### Scenario: Valid template

- **WHEN** `validateTemplate` reads a template whose markers all match the schema
- **THEN** it returns the markers, the fonts, and no problem with the severity `error`

#### Scenario: Marker with no schema field

- **WHEN** a template holds `dx:field:customer.phone` and the schema has no `customer.phone` field
- **THEN** validation reports the warning `unknown-field`

#### Scenario: Schema field with no marker

- **WHEN** the schema declares `customer.email` and no marker uses it
- **THEN** validation reports the warning `unused-field`

### Requirement: Structural template errors

Validation SHALL report an `error` for: a list nested deeper than 4 levels (`list-too-deep`); a list prototype that holds a footnote or endnote reference, a comment, or a vertical merge that crosses the prototype boundary (`unsupported-prototype-content`); a `w15:repeatingSection` that holds no item (`empty-list-prototype`); and a `dx:if`, `dx:unless`, or `dx:list` marker that sits inside a `dx:field` marker (`marker-inside-field`).

#### Scenario: List nested too deep

- **WHEN** a template nests five `dx:list` markers inside each other
- **THEN** validation reports the error `list-too-deep` on the fifth marker

#### Scenario: Prototype with a footnote

- **WHEN** the prototype of `dx:list:products` holds a footnote reference
- **THEN** validation reports the error `unsupported-prototype-content`

#### Scenario: Repeating section with more than one item

- **WHEN** a `w15:repeatingSection` marked `dx:list:products` holds 3 items
- **THEN** validation reports the warning `extra-list-items`
- **AND** the first item is the prototype

### Requirement: Text keyword markers

A template SHALL also accept text keywords of the form `{{ <path> }}` for scalar values. Spaces around the path SHALL be optional. The path SHALL follow the data path grammar. A keyword SHALL be found when Word splits its text across runs. A keyword SHALL NOT repeat, hide, or hold content. Text between `{{` and `}}` that is not a valid path SHALL NOT be a marker.

#### Scenario: Keyword split across runs

- **WHEN** a paragraph splits `{{ `, `customer.name`, and ` }}` across three runs
- **THEN** validation reports one keyword marker with the path `customer.name`

#### Scenario: Keyword inside a list

- **WHEN** a `{{ price }}` keyword sits inside `dx:list:products`
- **THEN** the keyword reads `price` from each item of `products`

#### Scenario: Braces that are not a keyword

- **WHEN** a paragraph holds the text `{{ total + tax }}`
- **THEN** validation reports no marker and no problem for that text

#### Scenario: Keyword across a control boundary

- **WHEN** the text `{{ customer.name }}` starts outside a content control and ends inside it
- **THEN** validation reports the warning `invalid-keyword`

### Requirement: Untrusted template input

Validation SHALL treat the template and the schema as attacker-controlled. It SHALL read the template through the bounded package reader, cap the number of markers at 10,000, parse tags without backtracking, and never resolve an external relationship.

#### Scenario: Too many markers

- **WHEN** a template holds 10,001 `dx:` markers
- **THEN** validation stops reading markers and reports the error `too-many-markers`

### Requirement: Markers in text boxes

A template marker SHALL be valid in the story of a text box (`w:txbxContent`) in the body, a header, or a footer, with the same kinds, levels, and structural rules as in the story that anchors the box. A path in a text box SHALL resolve in the list scope of the paragraph that anchors the box. Validation SHALL report a marker in a text box with the part name of the part that holds the box.

#### Scenario: Field in a text box

- **WHEN** a DrawingML text box anchored in a body paragraph holds `dx:field:name`
- **THEN** validation returns one `field` marker with the path `name` and the part name `/word/document.xml`, and no problem

#### Scenario: Text box in a list band

- **WHEN** a text box anchored in a paragraph of the `items` list prototype holds `dx:field:sku`
- **THEN** the field resolves against each item of `items`, and a schema entry `items[].sku` matches it

### Requirement: One copy of a text box gives markers

When a text box has a DrawingML copy of its story in `mc:Choice` and a VML copy in `mc:Fallback`, validation SHALL read the markers of the live copy only. The live copy SHALL be the DrawingML copy when the engine supports what `mc:Choice` requires, else the fallback. The other copy SHALL give no marker and no problem.

#### Scenario: Two copies of one text box

- **WHEN** a text box written by Word holds `dx:field:name` in its `mc:Choice` copy and in its `mc:Fallback` copy
- **THEN** validation returns one `field` marker for `name`
