# Design

## Context

- `Editor.positionAtPoint(clientX, clientY)` resolves client pixels to an `EditorPointPosition` (`part`, `paragraphId`, `offset`) in the active story, through layout hit testing, and does not move the selection. It returns `null` outside the active story, so a closed header or footer gives no position.
- The text blocks pane (`packages/angular/src/lib/text-blocks/`) already drags cards with Angular CDK drag-drop. `evaluateTextBlockDropTarget` checks the target on each `cdkDragMoved`, `insertDocxTextBlockAtPoint` inserts on `cdkDragEnded`, and `text-block-drop-overlay.component.ts` shows the outline and the reason. `@angular/cdk` is already a peer dependency of the Angular package.
- The designer facade (`packages/core/src/editor/template-designer.ts`, 651 lines) has `scopeAt(selection?)`, which reads the list scope at any selection, and `insertTemplateMarker`, which inserts at the live selection only.
- `writtenPathAt` (`template-designer-paths.ts`) applies the scope rule and gives `out-of-scope`. `landListTable` (`template-designer-list-table.ts`) refuses `no-table-here` for a site where a table cannot go, but only inside the insert.
- The **Fields** pane computes "unavailable at the caret" with `blockedScope`. The **Insert list table** dialog opens from `listTableOpen` in `report-designer-state.ts`, and lists the lists of the caret scope.

## Goals / Non-Goals

**Goals:**

- One source for the drop rule: the drop check and the insert give the same refusal at the same position.
- No caret move while the person drags.
- Reuse the CDK drag and the drop overlay of the text blocks pane, so both panes feel the same.

**Non-Goals:**

- A snap grid and free (absolute) field positions. These are steps 2 and 3 of the proposal.
- Native HTML5 drag events. The text blocks pane chose CDK, and the designer follows it.
- A drop into a closed header or footer. The person opens the header or footer first, as for a click insert.

## Decisions

### D1. The drop check lives in the core designer facade

New facade methods, in a new file `template-designer-drop.ts` so the facade stays small:

- `templateDropCheck(entry: { key, kind: 'field' | 'list' }, at: EditorPointPosition): TemplateDesignerResult` gives `{ ok: true }` or a refusal. It builds a collapsed `SemanticSelection` at `at`, reads `scopeAt(selection)`, and runs the same checks as the inserts:
  - `notFound` when `at.paragraphId` is not a paragraph of the active story part.
  - `locked` when the offset is strictly inside an inline content control, or inside a control that the user cannot edit. This reuses `insideInlineControl` from the list table code, moved to a shared helper.
  - The scope rule through `writtenPathAt` (`out-of-scope`, `invalid-path`).
  - For a list: `not-a-list` from the catalog type, and `no-table-here` from the site check of `landListTable`, which moves to a pure function `listTableSiteRefusal`.
- `insertTemplateMarker(marker, at?)` takes an optional position. With `at`, it runs the drop check first, then sets the selection to `at`, then runs the insert. When the insert refuses, it puts back the previous selection. The selection change is not an undo step, so the insert stays one undo step.

The Angular adapter only calls the facade. It does not compute scope or sites.

Alternatives:

- Check in the Angular layer with `blockedScope`. Rejected: the pane reads the scope at the caret, not at the pointer, and a second copy of the scope rule can drift.
- Move the caret on each drag move and read `scopeAt()`. Rejected: it moves the caret and the native selection during the drag, and each move triggers a revision of the designer signals.

### D2. The pane drags with Angular CDK, like the text blocks pane

Each available value entry and list entry of the **Fields** pane gets `cdkDrag`, with `cdkDragDisabled` for an unavailable entry, for preview, and for a read-only designer. On `cdkDragMoved` the pane calls `positionAtPoint` with the pointer, then `templateDropCheck`, and keeps the result in a signal. On `cdkDragEnded` the pane uses `event.dropPoint`:

- For a field, it calls `insertTemplateMarker({ kind: 'field', path }, at)` and focuses the editor.
- For a list, it moves the caret to the position, sets a new `listTableInitialList` signal in `report-designer-state.ts`, and opens the dialog. The dialog chooses that list when it is in its list of lists.

A row click still activates the entry. CDK starts a drag only after the pointer moves past its drag threshold (5 px by default), so a click does not start a drag. The drag preview shows the field name.

### D3. A shared internal drop overlay

`text-block-drop-overlay.component.ts` takes a `DocxTextBlockDropTarget`. The change extracts its body into an internal `drop-overlay/drop-feedback.component.ts` that takes a translated reason, an optional rect, and the pointer. The public text-block overlay becomes a thin wrapper with the same inputs, so its API does not change. The **Fields** pane uses the internal part with the designer refusal message from `report-designer-refusals.ts`.

For an invalid position the outline is the paragraph or the table cell under the pointer, from the host document of the editor, as the text blocks pane does for a table.

### D4. Autoscroll

The page stack scrolls when the pointer nears its top or bottom edge during the drag. The change checks first whether the text blocks pane gets this from CDK or from `surface-drag-autoscroll.ts`, and uses the same path.

## Risks / Trade-offs

- [The drop check runs on each pointer move] → It is a hit test, a tree lookup, and a scope walk. The scope walk uses the per-revision marker result of `report-designer-priorities`. The pane skips the check when the position has not changed since the last move.
- [The drop can land in a different place than the person expects, such as the end of a line] → The caret goes to the inserted field, so the person sees it, and one undo removes it.
- [A list drop opens a dialog that the person can cancel] → The caret has moved already. This is the same state as a click on the paragraph, so the person loses nothing.
- [CDK drag in jsdom] → The specs call the pane handlers with synthetic `CdkDragMove` and `CdkDragEnd` values and a stubbed `positionAtPoint`, as `text-blocks.spec.ts` does.
