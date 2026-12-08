# Spec Delta

## ADDED Requirements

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
