# report-template-aggregates Specification

## Purpose
Lets a report template compute a sum, a count, an average, a minimum, or a maximum over the items of a list at fill time, so the host does not have to put every total in the data.

## Requirements

### Requirement: Aggregate marker kinds

The tag grammar SHALL accept the kinds `sum`, `count`, `avg`, `min`, and `max` in the form `dx:<kind>:<path>`. An aggregate marker SHALL be an inline or block plain text or rich text control, as `dx:field` is. Any other control type SHALL produce the error `marker-control-mismatch`.

#### Scenario: Sum on a text control

- **WHEN** an inline plain text control carries the tag `dx:sum:vendas.TOTAL`
- **THEN** validation reports an aggregate marker of kind `sum` with the path `vendas.TOTAL`

#### Scenario: Aggregate on a picture control

- **WHEN** a picture control carries the tag `dx:count:vendas`
- **THEN** validation reports the error `marker-control-mismatch`

### Requirement: Aggregate path resolves through lists

An aggregate path SHALL resolve from the scope of the marker, as a field path does. Each segment that reaches a list SHALL expand into all items of that list, so nested lists flatten in document order. The path SHALL reach at least one list, or validation SHALL report the error `aggregate-without-list`.

#### Scenario: Total of one group

- **WHEN** a `dx:sum:vendas.TOTAL` control sits inside the `dias` list, and one day holds sales with `TOTAL` `10`, `20`, and `5.5`
- **THEN** the filled control for that day shows the sum `35.5`, formatted

#### Scenario: Grand total over nested lists

- **WHEN** a `dx:sum:dias.vendas.TOTAL` control sits in the root scope
- **THEN** the filled control shows the sum over every sale of every day

#### Scenario: Path with no list

- **WHEN** a control carries the tag `dx:sum:empresa`, and the schema declares `empresa` as text
- **THEN** validation reports the error `aggregate-without-list`

### Requirement: Count

`count` SHALL give the number of items that its path reaches. When the path ends at a list, each item of that list SHALL count. When the path ends at a value below a list, each item that has a value that is not `null` SHALL count.

#### Scenario: Count of a list

- **WHEN** a `dx:count:vendas` control fills with a `vendas` list of 4 items
- **THEN** the control shows `4`

#### Scenario: Empty list

- **WHEN** the same control fills with an empty `vendas` list
- **THEN** the control shows `0`

### Requirement: Numeric aggregates

`sum`, `avg`, `min`, and `max` SHALL read finite numbers only. A value that is not a finite number SHALL be skipped, and fill SHALL add the warning `type-mismatch` with the path. The result SHALL round to the declared decimal places of the item field, 2 by default.

#### Scenario: Text value in a sum

- **WHEN** a `dx:sum:vendas.TOTAL` control fills and one sale holds `"96,54"`
- **THEN** the sum skips that sale
- **AND** the warnings hold `type-mismatch` with the path `vendas.TOTAL`

#### Scenario: Average rounds

- **WHEN** a `dx:avg:vendas.TOTAL` control fills over `10`, `10`, and `11`, with 2 decimal places
- **THEN** the control shows the value `10.33`, formatted

### Requirement: Aggregates over no numbers

When no finite number is read, `sum` SHALL give `0`. `avg`, `min`, and `max` SHALL have no value, and SHALL follow the missing value rule of fields: an empty control and the warning `missing-value`, or a rejection with `strict: true`.

#### Scenario: Minimum of an empty list

- **WHEN** a `dx:min:vendas.TOTAL` control fills with an empty `vendas` list
- **THEN** the control is empty
- **AND** the warnings hold `missing-value` with the path `vendas.TOTAL`

### Requirement: Aggregate format

A numeric aggregate SHALL use the schema format of its item field, written with `[]` for each list segment, such as `dias[].vendas[].TOTAL`. The format SHALL be `number` or `currency`; any other declared type SHALL produce the validation error `aggregate-type`. `count` SHALL always be a `number` with 0 decimal places.

#### Scenario: Currency total

- **WHEN** the schema declares `vendas[].TOTAL` as `currency` `BRL`, the locale is `pt-BR`, and the sum is `1234.5`
- **THEN** the `dx:sum:vendas.TOTAL` control shows `R$ 1.234,50`

#### Scenario: Sum of a date field

- **WHEN** the schema declares `vendas[].DATA` as `date` and a control carries `dx:sum:vendas.DATA`
- **THEN** validation reports the error `aggregate-type`

### Requirement: Aggregate limits

Each list that an aggregate path reaches SHALL obey the `maxListElements` fill limit. One aggregate SHALL read at most `maxBlocks` values in all. When a path passes either limit, fill SHALL return a rejection with the code `limit-exceeded`. No number from the data SHALL size an allocation or bound a loop.

#### Scenario: Too many values

- **WHEN** a `dx:sum:dias.vendas.TOTAL` control reaches more values than `maxBlocks`
- **THEN** fill returns a rejection with the code `limit-exceeded` and no bytes
