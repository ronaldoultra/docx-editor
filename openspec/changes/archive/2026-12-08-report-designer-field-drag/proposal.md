# Proposal

## Why

People who design reports in other tools, such as ReportBuilder, drag each field from a field list onto the page. In `<docx-report-designer>` a person must first click at the target place and then activate the field in the **Fields** pane. Drag and drop from the **Fields** pane was out of scope in `report-designer-priorities`, and this change adds it.

This change is the first of three steps toward a ReportBuilder-like workflow:

1. Drag a field from the **Fields** pane to a text position or a table cell (this change).
2. Show a snap grid in design view, from the existing `DrawingColumnGrid` (a later change).
3. Free fields in floating text boxes for the header, the footer, and the top of the report (a later change). This step first needs a check that validation and fill read controls inside text boxes.

## What Changes

- A new designer facade check gives, for a position under the pointer, whether a catalog entry can drop there, without a change to the selection or the document. It uses the same scope rule and refusal codes as the insert from the **Fields** pane.
- The designer facade inserts a field marker at a given position, as one undo step. A refused insert keeps the document and the previous selection.
- In the **Fields** pane, each available value entry drags with Angular CDK drag-drop. During the drag, the pane checks the target under the pointer and marks an invalid target with its reason. A drop inserts the field marker at the position under the pointer.
- A list entry drags too. A drop moves the caret to the position under the pointer and opens the **Insert list table** dialog for that list.
- Activation by click or keyboard does not change. Drag is an extra pointer path, not a replacement.
- New strings for the drop reasons in `en.json` and `pt-BR.json`.

**Out of scope**

- A visible snap grid in design view (step 2).
- Fields in floating text boxes, and any free (absolute) position of a field (step 3).
- Drag of a marker that is already in the document to a new position.
- Drag of an image entry. An image marker wraps a picture that is already in the document.
- Drop of aggregates and system fields. They come from `report-designer-priorities`, and can use the same check when that change is done.

## Capabilities

### New Capabilities

None.

### Modified Capabilities

- `report-template-designer`: adds a drop check and a field insert at a given position.
- `angular-report-designer`: the **Fields** pane drags value entries and list entries onto the page, with live feedback for an invalid target.

## Impact

- `packages/core/src/editor/template-designer.ts` and a new file beside it for the drop check (the facade file stays far from the 1000-line cap).
- `packages/angular/src/lib/report-designer/fields-pane.component.ts`, `report-designer.component.ts`, and the list table dialog open path.
- The drop overlay of `packages/angular/src/lib/text-blocks/` is reused through a shared internal part. The public text-block API does not change.
- `packages/core/src/i18n/en.json` and `pt-BR.json`.
- `docs/guides/report-templates.mdx`.
