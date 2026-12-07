# report-template-comparisons Specification

## Purpose
Lets a `dx:if` or `dx:unless` marker test a value against a constant, so a template can show or hide content by a threshold or a status without a flag in the data.

## Requirements

### Requirement: Comparison grammar

After the path, a `dx:if` or `dx:unless` tag SHALL accept one operator and one literal, with no spaces: `dx:if:<path><op><literal>`. The operators SHALL be `=`, `!=`, `<`, `<=`, `>`, and `>=`. A literal SHALL be a decimal number, `true`, `false`, or a string in double quotes that holds no double quote. A tag without an operator SHALL keep the truthy test.

#### Scenario: Number comparison

- **WHEN** a control carries the tag `dx:if:valor<0`
- **THEN** validation reports an `if` marker with the path `valor`, the operator `<`, and the number `0`

#### Scenario: String comparison

- **WHEN** a control carries the tag `dx:unless:status="CANCELADA"`
- **THEN** validation reports an `unless` marker with the path `status`, the operator `=`, and the string `CANCELADA`

#### Scenario: Truthy test kept

- **WHEN** a control carries the tag `dx:if:order.hasDiscount`
- **THEN** the marker keeps the truthy test of the conditional content rule

### Requirement: Invalid comparisons

A comparison that does not parse SHALL produce the error `invalid-comparison`. The operators `<`, `<=`, `>`, and `>=` with a string, `true`, or `false` literal SHALL produce `invalid-comparison`. A comparison on a kind other than `if` and `unless` SHALL produce `invalid-path`. The literal SHALL be at most 64 UTF-16 code units.

#### Scenario: Unclosed string

- **WHEN** a control carries the tag `dx:if:status="ABERTA`
- **THEN** validation reports the error `invalid-comparison`

#### Scenario: Ordered string comparison

- **WHEN** a control carries the tag `dx:if:status>"A"`
- **THEN** validation reports the error `invalid-comparison`

#### Scenario: Comparison on a field

- **WHEN** a control carries the tag `dx:field:valor>0`
- **THEN** validation reports the error `invalid-path`

### Requirement: Comparison evaluation

A number literal SHALL compare with a finite number value by numeric order. A string literal SHALL compare with a string value by exact code unit equality. `true` and `false` SHALL compare with a boolean value. A missing or `null` value SHALL make every comparison false.

#### Scenario: Negative value shown

- **WHEN** a `dx:if:valor<0` control fills with `valor` `-12.5`
- **THEN** the filled document keeps the content of the control

#### Scenario: Missing value

- **WHEN** a `dx:unless:status="CANCELADA"` control fills and the data has no `status`
- **THEN** the comparison is false, and the filled document keeps the content

### Requirement: Comparison type mismatch

When the value type does not match the literal type, the comparison SHALL be false, and fill SHALL add the warning `type-mismatch` with the path. With `strict: true`, fill SHALL return a rejection with the code `type-mismatch`.

#### Scenario: Text against a number

- **WHEN** a `dx:if:valor<0` control fills with `valor` `"-12,50"`
- **THEN** the filled document does not hold the content of the control
- **AND** the warnings hold `type-mismatch` with the path `valor`

### Requirement: Comparison with the schema

When the schema declares the type of the path, validation SHALL report the error `invalid-comparison` for a literal whose type cannot match: a number literal against `text`, `date`, `boolean`, or `image`, a string literal against `number`, `currency`, or `boolean`, and `true` or `false` against any type other than `boolean`.

#### Scenario: Number literal against a text field

- **WHEN** the schema declares `status` as `text` and a control carries `dx:if:status>0`
- **THEN** validation reports the error `invalid-comparison`
