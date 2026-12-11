# report-field-catalog Specification

## Purpose
Gives a template author the list of data paths that a report template can use, with their types and list scopes, from a template schema and from sample data, and infers a first schema from sample data.

## Requirements

### Requirement: Field catalog from a schema and sample data

The catalog SHALL list each data path that the schema declares or that the sample data holds. Each entry SHALL have the full schema key (with `[]` for list segments), the type, the list scope (the list path that holds it, or none), and its source: `schema`, `sample`, or `both`. A list SHALL be an entry of type `list` whose children are the paths of its elements.

#### Scenario: Paths from sample data

- **WHEN** the sample data is `{ "company": "A", "dias": [{ "DTACOMP": "2026-12-01", "vendas": [{ "TOTAL": 10 }] }] }`
- **THEN** the catalog holds `company` (text), `dias` (list), `dias[].DTACOMP` (date), `dias[].vendas` (list), and `dias[].vendas[].TOTAL` (number)

#### Scenario: Schema and sample agree

- **WHEN** the schema declares `dias[].vendas[].TOTAL` as `currency` and the sample data holds the same path
- **THEN** the entry has the type `currency` and the source `both`

#### Scenario: Schema path with no sample value

- **WHEN** the schema declares `customer.active` and the sample data has no `customer`
- **THEN** the entry exists with the source `schema`

### Requirement: Schema type wins over the sample type

When the schema declares a path, the catalog SHALL use the schema type and format. When the sample value does not match the schema type, the entry SHALL carry a `type-mismatch` note. A path that only the sample data holds SHALL get the inferred type.

#### Scenario: Sample does not match the schema

- **WHEN** the schema declares `period.start` as `date` and the sample value is `42`
- **THEN** the entry has the type `date` and a `type-mismatch` note

### Requirement: Fields in scope

For a given list scope, the catalog SHALL return the paths that a marker at that scope can use. Paths of the current element SHALL be relative. Paths of an outer list element SHALL NOT be offered. Paths outside every list SHALL be offered with the `$.` prefix inside a list, and with no prefix outside every list.

#### Scenario: Scope of a sale row

- **WHEN** the scope is `dias[].vendas[]`
- **THEN** the catalog offers `TOTAL` and `produtos`, offers `$.company`, and does not offer `DTACOMP`

#### Scenario: Root scope

- **WHEN** the scope is the root
- **THEN** the catalog offers `company` and `dias`, and offers no path inside `dias`

### Requirement: Infer a schema from sample data

The engine SHALL infer a schema with `version` 1 from sample data. A finite number SHALL be `number`. A string that is a valid ISO 8601 date SHALL be `date` with the pattern `dd/MM/yyyy`. A boolean SHALL be `boolean`. An object with `bytes` and an image `contentType` SHALL be `image`. Any other scalar SHALL be `text`. The inferred schema SHALL pass `validateTemplate` schema checks.

#### Scenario: Infer types

- **WHEN** the sample holds `{ "total": 1.5, "date": "2026-12-01", "paid": true, "name": "A" }`
- **THEN** the schema declares `total` as `number`, `date` as `date` with `dd/MM/yyyy`, `paid` as `boolean`, and `name` as `text`

#### Scenario: Mixed list elements

- **WHEN** the first list element holds `QTD: 2` and a later element holds `QTD: "2"`
- **THEN** the schema declares `items[].QTD` as `number` from the first finite value, and the catalog entry carries a `type-mismatch` note

### Requirement: Untrusted sample data

The catalog and the inference SHALL read own properties only. They SHALL skip the keys `__proto__`, `constructor`, and `prototype`, and keys that are not valid path segments. They SHALL read at most the first 100 elements of each list, at most 8 levels, and at most 2,000 paths, and SHALL report `limit-exceeded` when a limit stops the walk.

#### Scenario: Forbidden key

- **WHEN** the sample data holds the own key `__proto__`
- **THEN** the catalog holds no entry for it and no prototype changes

#### Scenario: Large list

- **WHEN** a list in the sample data holds 50,000 elements
- **THEN** the catalog reads the first 100 elements only
