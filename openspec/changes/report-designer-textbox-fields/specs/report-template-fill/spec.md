# Spec Delta

## MODIFIED Requirements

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

## ADDED Requirements

### Requirement: Drawing ids in list copies

Each copy of a list prototype SHALL give every drawing that it holds, a text box or a picture, a `wp:docPr` id that no other drawing of the same part uses. The ids SHALL depend only on the template and the data, so the same inputs give the same bytes.

#### Scenario: Text box in a repeated band

- **WHEN** a list prototype holds a text box with `wp:docPr id="7"` and the list has two items
- **THEN** the filled part has two text boxes with two different `wp:docPr` ids

#### Scenario: Picture in a repeated band

- **WHEN** a list prototype holds a `dx:image` picture and the list has three items
- **THEN** the three pictures of the filled part have three different `wp:docPr` ids
