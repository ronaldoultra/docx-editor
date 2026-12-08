# Proposal

## Why

`report-designer-field-drag` (step 1) and `report-designer-snap-grid` (step 2) move `<docx-report-designer>` toward a ReportBuilder-like workflow. This change is step 3. In ReportBuilder, the person puts a field anywhere on the page, and it lines up with the grid. The designer puts a field only in the text flow. A floating text box can sit anywhere on the page and snaps to the grid, but the designer cannot put a field in a new box, and the template rules do not say that a field in a text box is valid.

A probe of the current engine (recorded in `design.md`) shows that `validateTemplate` and `fillTemplate` already read and fill a `dx:field` in a DrawingML text box, in the body and in a header, and a list inside a text box. It also found two defects that a text box field makes common:

- A text box that Word writes has two copies of its story: the DrawingML `mc:Choice` and the VML `mc:Fallback`. Validation reports each marker in it twice, so the outline, the problem count, and the schema match see two fields.
- Fill copies a list prototype with its drawings, and every copy keeps the same `wp:docPr` id. A text box or a picture in a repeated band then gives duplicate drawing ids, which Word can report as unreadable content.

## What Changes

- The template model accepts template markers in the story of a text box (`w:txbxContent`) in the body, a header, or a footer. The list scope of a marker in a text box is the list scope of the paragraph that anchors the box.
- Validation, the designer outline, and fill read the markers of the live copy of a text box only. The other copy (the VML fallback when the DrawingML copy is live) gives no marker. Save already writes the live copy over the fallback, so the filled file holds both copies with the same values.
- Fill gives each drawing in a list copy a new `wp:docPr` id that is unique in its part. This applies to text boxes and to pictures.
- The designer facade inserts a field marker when the caret is in a text box, with the scope and lock rules of the body, and the drop check accepts a position in a text box.
- A new designer command, `insertTemplateFieldBox(path, at)`, inserts a floating text box at a margin position with one field marker in it, as one undo step. The box fits its text. It goes where a text box insert goes: a body paragraph outside a table, in edit mode.
- `<docx-report-designer>` gets a drop mode in the **Fields** pane: **In the text** (today) or **Text box**, as a two-way `fieldDropMode` input. In **Text box** mode, a dragged value entry shows the planned box, snapped to the grid with its guides, and the drop inserts the box at the snapped place. A list entry does not drag in **Text box** mode.
- New strings for the drop mode in `en.json` and `pt-BR.json`.

**Out of scope**

- A field box in a header or a footer, or in a table cell. Text box insert refuses these today.
- A list table or a condition in a new text box. The person can still put one in a box by hand.
- A field box whose width follows the longest sample value. The box fits its text when it is filled.
- A properties panel for the box (border, fill). The box takes the default text box style.

## Capabilities

### New Capabilities

None.

### Modified Capabilities

- `report-template-model`: markers in text box stories are valid, their list scope, and the copy of a text box that gives markers.
- `report-template-fill`: fill reaches text box stories, and drawing ids stay unique in list copies.
- `report-template-designer`: field insert and drop check in a text box, the outline entry of a marker in a text box, and the new field box command.
- `angular-report-designer`: the **Fields** pane drop mode and the snapped field box drop.

## Impact

- `packages/core/src/template/template-marker-walk.ts`: skip the copy of a text box that is not live.
- `packages/core/src/template/template-fill-list.ts` (or the prototype copy step): new `wp:docPr` ids for drawings in each copy.
- `packages/core/src/editor/template-designer*.ts`: the scope of a caret in a text box, the drop check in a text box, and `insertTemplateFieldBox`.
- `packages/angular/src/lib/report-designer/` and the Fields pane: the drop mode, the snapped plan, and the drop.
- `packages/core/src/i18n/en.json` and `pt-BR.json`.
- `docs/guides/report-templates.mdx` and `examples/angular/e2e/`.
