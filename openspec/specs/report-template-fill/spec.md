# report-template-fill Specification

## Purpose
Turns a report template and a data object into a filled DOCX, with repeated lists, resolved conditionals, formatted values, and images, without an editor or a DOM.

## Requirements

### Requirement: Fill a template

`fillTemplate` SHALL take template bytes, a data object, and options that can hold a schema. It SHALL return the filled DOCX bytes and a list of warnings, or a typed rejection. It SHALL run without a DOM, in a browser, a Web Worker, and Node.js. It SHALL NOT change the template bytes it receives.

#### Scenario: Fill an order template

- **WHEN** `fillTemplate` fills an order template with a customer name and 3 products
- **THEN** it returns DOCX bytes in which the customer name and the 3 product rows appear
- **AND** the template bytes are unchanged

#### Scenario: Template that is not a DOCX

- **WHEN** `fillTemplate` receives bytes that are not a readable DOCX package
- **THEN** it returns a rejection with the code `invalid-template`

### Requirement: Fill reaches every story

Fill SHALL process markers in the document body, in every header and footer part, in table cells and nested tables of those stories, and in the text boxes of those stories. In a text box with a DrawingML copy and a VML copy of its story, fill SHALL fill the live copy, and the filled file SHALL hold the same filled content in both copies.

#### Scenario: Field in a footer

- **WHEN** the default footer holds `dx:field:company.name`
- **THEN** the filled footer shows the company name on every page

#### Scenario: Field in a text box

- **WHEN** a text box in the body holds `dx:field:name` and the data has `name: "Ana"`
- **THEN** the filled text box shows `Ana`, and no `dx:` control is left

#### Scenario: Both copies of a text box

- **WHEN** a text box written by Word holds `dx:field:name` in its `mc:Choice` copy and its `mc:Fallback` copy
- **THEN** both copies in the filled file show the filled value

### Requirement: Field values

A `dx:field` marker SHALL show its value formatted by its schema type. The first run of the control content SHALL give the formatting of the value. A `\n` in a text value SHALL become a line break and a `\t` SHALL become a tab. Other control characters SHALL be removed.

#### Scenario: Text field keeps its formatting

- **WHEN** a bold, red `dx:field:customer.name` control receives `"Ana Souza"`
- **THEN** the filled document shows `Ana Souza` in bold and red

#### Scenario: Multi-line text

- **WHEN** a `dx:field:customer.address` control receives `"Rua A, 10\nSão Paulo"`
- **THEN** the filled document shows the two parts on two lines of the same paragraph

### Requirement: Text keyword values

Fill SHALL replace each text keyword with the formatted value of its path, in one pass, with the run formatting of the first character of the keyword. A value that holds keyword text SHALL NOT fill again. A keyword with no value SHALL follow the missing-value rules of a field. The option `keywords: false` SHALL leave all keyword text unchanged.

#### Scenario: Keyword keeps its formatting

- **WHEN** a bold `{{ customer.name }}` keyword receives `"Ana Souza"`
- **THEN** the filled document shows `Ana Souza` in bold, with no braces

#### Scenario: Single pass

- **WHEN** `{{ a }}` receives `"{{ b }}"` and `{{ b }}` receives `"x"`
- **THEN** the first keyword shows `{{ b }}` and the second shows `x`

#### Scenario: Missing keyword value

- **WHEN** the data has no `customer.phone` and the template holds `{{ customer.phone }}`
- **THEN** the keyword text is removed
- **AND** the warnings hold `missing-value` with the path `customer.phone`

#### Scenario: Keywords turned off

- **WHEN** a template with `{{ customer.name }}` fills with `keywords: false`
- **THEN** the filled document shows `{{ customer.name }}`

### Requirement: Value formatting

Fill SHALL format values with the locale of the options, else the schema locale, else `pt-BR`. `number` SHALL use the declared decimal places. `currency` SHALL use the declared ISO 4217 code. `date` SHALL read an ISO 8601 string and write the declared pattern. `boolean` SHALL write the declared true and false labels. A value whose type does not match SHALL produce the warning `type-mismatch` and an empty field.

#### Scenario: Currency in pt-BR

- **WHEN** a `currency` field with the code `BRL` receives `1234.5` and the locale is `pt-BR`
- **THEN** the field shows `R$ 1.234,50`

#### Scenario: Date pattern

- **WHEN** a `date` field with the pattern `dd/MM/yyyy` receives `"2026-12-01"`
- **THEN** the field shows `01/12/2026`

#### Scenario: Number for a currency field

- **WHEN** a `currency` field receives the string `"abc"`
- **THEN** the field is empty
- **AND** the warnings hold `type-mismatch` with the path of the field

### Requirement: Lists repeat their prototype

A `dx:list` marker SHALL repeat its prototype once for each element of the array at its path, in array order. Paths inside each copy SHALL resolve against the element. An empty or missing array SHALL remove the marker and its prototype. Copies SHALL follow the identity rules of repeating section clones.

#### Scenario: Product rows in a table

- **WHEN** a table holds a header row, a `dx:list:products` row, and a totals row, and `products` has 3 elements
- **THEN** the filled table holds the header row, 3 product rows in array order, and the totals row

#### Scenario: Empty list

- **WHEN** `products` is an empty array
- **THEN** the filled table holds the header row and the totals row only

#### Scenario: Header row repeats across pages

- **WHEN** the header row sets `w:tblHeader` and the 500 product rows fill more than one page
- **THEN** each page of the table starts with the header row

### Requirement: Nested lists

A `dx:list` marker inside another list's prototype SHALL repeat once for each element of the array at its path in the current element. Nesting SHALL be limited to 4 levels.

#### Scenario: Sales grouped by date in one table

- **WHEN** a table holds a column header row and a `dx:list:dias` band of a date row, a `dx:list:vendas` row, and a footer row with `{{ totals.count }}` and `{{ totals.TOTAL }}`, and the data has 2 dates with 4 and 5 sales
- **THEN** the filled table holds the column header row, then for each date its date row, its sale rows in order, and its footer row with that date's count and sum

#### Scenario: Product subreport under each sale

- **WHEN** a `dx:list:vendas` band holds a sale row and a nested `dx:list:produtos` row, and the first sale has 2 products and the second has none
- **THEN** the first sale row is followed by its 2 product rows
- **AND** the second sale row is followed by no product row

#### Scenario: Categories with products

- **WHEN** a `dx:list:categories` prototype holds a `dx:list:products` prototype, and the data has 2 categories with 2 and 3 products
- **THEN** the filled document shows the first category with 2 products, then the second category with 3 products

### Requirement: Group flat rows

`groupRows` SHALL nest flat rows into ordered group levels without changing its input. A new group SHALL start when the key of a level changes from the previous row. Each group SHALL hold `key`, the fields of its first row, its child list, and `totals` with the row count and the declared sums. The result SHALL hold the first level list and the grand `totals`.

#### Scenario: Sales by date

- **WHEN** `groupRows` receives 9 sale rows sorted by `DTACOMP`, 4 on `2026-11-06` and 5 on `2026-11-09`, grouped `{ by: 'DTACOMP', as: 'dias' }` with `items: 'vendas'` and `sum: ['QTD', 'TOTAL']`
- **THEN** the result has 2 elements in `dias`, with 4 and 5 elements in `vendas`
- **AND** each date holds `totals.count` and the sums of `QTD` and `TOTAL` for its rows
- **AND** the result `totals` hold the count 9 and the grand sums

#### Scenario: Unsorted rows

- **WHEN** the rows have the dates `2026-11-06`, `2026-11-09`, and `2026-11-06` in that order
- **THEN** the result has 3 date groups

### Requirement: Group sums

Sums SHALL read finite numbers and round to the declared decimal places, 2 by default. A value that is not a finite number SHALL count as 0 and add a `type-mismatch` warning.

#### Scenario: Decimal sums

- **WHEN** a group sums `TOTAL` over `17.32`, `96.54`, `96.54`, and `96.54`
- **THEN** the group `totals.TOTAL` is `306.94`

#### Scenario: Text in a sum field

- **WHEN** a group sums `TOTAL` and one row holds `"96,54"`
- **THEN** that row counts as 0
- **AND** the warnings hold `type-mismatch` with the field `TOTAL`

### Requirement: Data helper limits

`groupRows` and `attachRows` SHALL refuse with `limit-exceeded` for more than 200,000 rows or more than 3 group levels. They SHALL refuse with `invalid-path` for a key or list name `__proto__`, `constructor`, or `prototype`. They SHALL read own properties only.

#### Scenario: Forbidden list name

- **WHEN** `groupRows` receives `{ by: 'DTACOMP', as: '__proto__' }`
- **THEN** it refuses with `invalid-path`

### Requirement: Attach detail rows

`attachRows` SHALL put each child row under the parent rows whose `on` field has the same value, in child order, in a list named `as`. A parent with no child row SHALL get an empty list. It SHALL return new objects and SHALL NOT change its inputs.

#### Scenario: Products under sales

- **WHEN** `attachRows` receives 2 sales and 3 product rows, 2 with the `VENDA_ID` of the first sale and 1 with the `VENDA_ID` of the second, with `{ on: 'VENDA_ID', as: 'produtos' }`
- **THEN** the first sale holds 2 elements in `produtos` and the second holds 1

### Requirement: Conditional content

A `dx:if` marker SHALL keep its content when its value is truthy and remove the marker and its content when not. `dx:unless` SHALL do the opposite. A value SHALL be falsy when it is missing, `null`, `false`, `0`, an empty string, or an empty array.

#### Scenario: Discount row hidden

- **WHEN** a row-level `dx:if:order.hasDiscount` control wraps a table row and `order.hasDiscount` is `false`
- **THEN** the filled table does not hold that row

#### Scenario: Empty list message

- **WHEN** a `dx:unless:products` control holds the paragraph "No products" and `products` is empty
- **THEN** the filled document shows "No products"

### Requirement: Images

A `dx:image` marker SHALL replace the picture of its control with the image value: an object with `bytes` and a `contentType` of `image/png`, `image/jpeg`, or `image/gif`. The picture SHALL keep the size of the template picture. Fill SHALL NOT fetch a URL. A missing or invalid image SHALL keep the template picture and produce a warning.

#### Scenario: Product photo

- **WHEN** a `dx:image:photo` marker in the product prototype receives PNG bytes for each product
- **THEN** each product row shows its own photo at the template picture size

#### Scenario: URL instead of bytes

- **WHEN** a `dx:image` marker receives the string `"https://example.com/a.png"`
- **THEN** fill does not make a network request
- **AND** the warnings hold `invalid-image`

### Requirement: Missing values

A field whose path has no value SHALL be empty, and fill SHALL add the warning `missing-value`. Fill SHALL NOT leave placeholder prompt text in a filled field, and SHALL clear `w:showingPlcHdr`. With the option `strict: true`, the first missing value or type mismatch SHALL return a rejection, and no bytes.

#### Scenario: Missing value in normal mode

- **WHEN** a `dx:field:customer.phone` control shows the placeholder "Click to enter text" and the data has no `customer.phone`
- **THEN** the field is empty
- **AND** the warnings hold `missing-value` with the path `customer.phone`

#### Scenario: Missing value in strict mode

- **WHEN** the same template fills with `strict: true`
- **THEN** fill returns a rejection with the code `missing-value` and no bytes

### Requirement: Output cleanup

With the default option `markers: 'remove'`, fill SHALL remove every `dx:` content control from the output and keep its filled content. With `markers: 'keep'`, fill SHALL keep the controls and their tags. Content controls that are not markers SHALL stay in both modes.

#### Scenario: Default output has no markers

- **WHEN** a template fills with the default options
- **THEN** the output holds no content control whose tag starts with `dx:`
- **AND** a non-marker dropdown control in the template is still present

### Requirement: Fill limits

Fill SHALL treat the template and the data as untrusted. It SHALL refuse with `limit-exceeded` when a list has more than 10,000 elements, when the filled body would hold more than 200,000 blocks and rows, or when a string is longer than 32,768 characters. A caller MAY lower these limits. Data lookups SHALL read own properties only.

#### Scenario: List over the limit

- **WHEN** `products` has 10,001 elements
- **THEN** fill returns a rejection with the code `limit-exceeded` and the path `products`

#### Scenario: Inherited property

- **WHEN** a marker path is `customer.toString` and `customer` has no own `toString` property
- **THEN** the field is empty and the warnings hold `missing-value`

### Requirement: Filled output stays valid

The filled DOCX SHALL reopen in the engine with a stable `canonicalOoxmlFingerprint` after a second save, and SHALL open in Word without a repair prompt. A fill with the same inputs SHALL produce the same bytes.

#### Scenario: Deterministic output

- **WHEN** the same template and data fill twice
- **THEN** both outputs are byte-identical

### Requirement: Drawing ids in list copies

Each copy of a list prototype SHALL give every drawing that it holds, a text box or a picture, a `wp:docPr` id that no other drawing of the same part uses. The ids SHALL depend only on the template and the data, so the same inputs give the same bytes.

#### Scenario: Text box in a repeated band

- **WHEN** a list prototype holds a text box with `wp:docPr id="7"` and the list has two items
- **THEN** the filled part has two text boxes with two different `wp:docPr` ids

#### Scenario: Picture in a repeated band

- **WHEN** a list prototype holds a `dx:image` picture and the list has three items
- **THEN** the three pictures of the filled part have three different `wp:docPr` ids
