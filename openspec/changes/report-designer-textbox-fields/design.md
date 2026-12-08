# Design

## Context

See `proposal.md` for the motivation. This section records what the engine does today.

### Probe of validate and fill (2026-12-08)

A temporary `bun test` built templates with `templateDocxBytes` and ran `validateTemplate` and `fillTemplate` on them. The probe file was not kept.

| Template | `validateTemplate` | `fillTemplate` |
| --- | --- | --- |
| `dx:field:name` in a DrawingML text box in the body | 1 `field` marker, no problem | `Ana` in the box, no control left |
| The same box in a header | 1 marker in `/word/header1.xml` | filled |
| The box as Word writes it: `mc:Choice` (DrawingML) and `mc:Fallback` (VML), each with the field | **2** `field` markers | both copies filled |
| A row band `dx:list:items` whose row holds a text box with `dx:field:sku` | `list` + `field`, no problem | 2 boxes, `A1` and `B2`, **both with `wp:docPr id="7"`** |
| A row band inside a text box | `list` + `field`, no problem | filled |

The marker walk (`template-marker-walk.ts`) goes into every child node, so it reaches `w:txbxContent` in both branches of `mc:AlternateContent`. Fill copies list prototypes node by node, and nothing in the template lane touches `wp:docPr`. `writeOoxmlPackage` already runs `textboxFallbackExportPackageSteps`, which copies the live DrawingML story over the VML fallback on save.

### Text box insert today

`insertTextbox(surface, at, fit, marginPosition)` in `editor/textbox-commands.ts` inserts a floating box. It refuses outside edit mode, outside the body or a frame scope, and away from a laid-out body paragraph. With `fit: 'text'`, the box writes `a:spAutoFit`. The text blocks pane already uses this for its `'textbox'` mode: `planTextBlockDrop` asks the `textBoxPlacement` query for the planned box, snaps it through the root snap state, and inserts it at a margin position (`text-blocks/text-block-drop-snap.ts`).

## Goals / Non-Goals

**Goals:**

- One marker for each field, wherever a text box keeps two copies of its story.
- Valid drawing ids after fill, for text boxes and for pictures.
- A field box drop that uses the same placement and snap path as the text block drop, so a field box and a text block box line up the same way.

**Non-Goals:**

- A new text box model. The field box is an ordinary text box.
- A change to `insertTextbox` refusals. The field box takes them as they are.

## Decisions

### D1. The marker walk reads the live copy of `mc:AlternateContent`

The walk SHALL treat `mc:AlternateContent` as the layout does: it reads the branch that `selectedRunLevelMcBranch` selects (the selection that `resolveRunLevelMcAtom` uses) and skips the other one. Fill has its own walk (`template-fill-story.ts`), and it uses the same selection through `template-mc-branch.ts`, so it fills only the live copy. Save copies the live story over the fallback.

The selection reads the `mc:Choice` `Requires` prefixes through the namespace bindings above the node, so both walks carry the namespace scope. The unit cache of the marker walk adds a key of the inherited scope to its cache key.

- _Alternative: read both copies and merge equal markers._ Two copies can differ (an older editor changed one), and a merge would need a rule for which copy wins. The live copy is the one the person sees and edits.
- _Alternative: fill both copies._ That is today's behavior, and it gives two markers in validation. Save already makes the fallback equal to the live copy, so a fill of the fallback is wasted work.

The fallback sync skips a part that exceeds its node budget. In that part the fallback keeps the template text. The walk then still reads only the live copy, and Word shows the live copy, so the result stays correct for Word.

### D2. Fill renumbers `wp:docPr` ids of list copies

After the stories are filled, one step (`template-fill-drawing-ids.ts`) reads the `wp:docPr` ids of the filled stories in fill order and document order. Each `wp:docPr` whose id an earlier one already uses gets a new id. A list copy follows its prototype, so the first copy keeps the ids of the template and the second and later copies get new ids. The new ids start above the largest `wp:docPr` id of the package and skip VML shape numbers, as `allocateDrawingPropertyId` does, so a later insert in the engine does not collide. The result depends only on the inputs.

The store has no tree op that sets a `wp:docPr` id, so the step rewrites the filled package with `replaceNodesForExport`, after the last story transaction. Word treats these ids as global to the document, so the step reads the ids of the whole package.

- _Alternative: renumber all drawings of the part on save._ That changes ids of a template that never repeated anything, and changes the bytes of files the person did not change. The chosen step changes only an id that is used a second time.
- _Alternative: renumber inside `expandRepeatingSection`._ The op sees one part only, and Word needs ids that are unique in the package.

### D3. A caret in a text box uses the scope of the anchor paragraph

The designer computes the list scope, the lock checks, and the drop check from the paragraph that anchors the box when the caret or the position is in a text box. The anchor paragraph comes from the frame scope of the surface (`hostParagraphId`). The outline sorts a marker in a box at the place of its anchor.

Task 2.1 found that the facade already does this. The story of a text box is in the tree of its part, under the run that holds the drawing. `parentNodeOf` goes up from a paragraph in the box through the drawing nodes to the anchor paragraph, so the scope walk, the lock walk, and the marker walk pass the controls that hold the anchor. The outline is in tree order, so a marker in a box comes at the place of the run that anchors the box. The surface keeps the body story scope while a text box is open for edits, so the drop check accepts a position in a body box. No code reads `hostParagraphId` for this. The tests in `template-designer-textbox.test.ts` keep the behavior.

### D4. `insertTemplateFieldBox` composes two existing commands in one transaction

The command checks the field path at the anchor paragraph first (as `templateDropCheck` does for a field), then runs the text box insert with `fit: 'text'` and the margin position, then inserts the field control in the empty paragraph of the new box. The three steps run in one undo group, so one undo removes the box. A refusal of any step restores the selection and the document.

- _Alternative: build the box XML with the field inside._ That duplicates the text box builder and the field control builder, and they would drift.

Task 2.2 gives the position as the drop point and the margin offsets (`TemplateFieldBoxAt`), because `insertTextBox` finds the page and the anchor paragraph from the drop point. `textboxAnchorAt` gives the anchor paragraph and offset that the insert will use, so the field check runs before any write. The undo group is a history group from `TemplateDesignerHost.beginHistoryGroup`: `insertTextBox` and `insertContentControl` now accept `historyGroup`, and the gated write of the content control commands takes the group of its command. A field that refuses after the box landed undoes the box and puts back the scope and the selection.

### D5. The Fields pane drop mode reuses the text block plan

The Angular Fields pane gets a radio group like the text blocks pane, bound to `fieldDropMode`. In `'textbox'` mode the drag uses a shared plan function, moved from `text-blocks/text-block-drop-snap.ts` to a place that both panes import, with the `fit: 'text'` placement. The pane shows the planned box as the text block drag does, and the snap guides through the root snap state. The designer passes its effective `snap` (with the shown grid) to the inner editor, so the same snap state applies.

### D6. Strings

New keys in `en.json` and `pt-BR.json`: `report.fields.dropMode.label`, `report.fields.dropMode.text`, `report.fields.dropMode.textbox`, and `report.fields.listNotInBox`. The refusal reasons of a text box insert reuse the keys of the text blocks pane where they exist.

## Risks / Trade-offs

- [A long value does not fit the box] → The box writes `a:spAutoFit`, so Word grows it. The preview task checks that the engine layout also grows it. If it does not, the task records the gap and the box starts wider.
- [A file from another editor has a fallback that differs from the choice] → The walk reads the live copy only, so a field that exists only in the fallback is not found. This matches what Word shows.
- [Renumbered ids change bytes of templates with pictures in bands] → Those files had duplicate ids, which is the defect. Deterministic numbering keeps fill output stable.
- [The drop mode adds a control to a busy pane] → It is two radio buttons, as in the text blocks pane, and the default keeps the current behavior.

## Migration Plan

No migration. Templates with fields in text boxes already fill. A template with a Word text box now gives one marker in place of two.
