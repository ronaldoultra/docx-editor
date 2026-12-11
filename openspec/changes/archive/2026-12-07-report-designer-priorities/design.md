# Design

## Context

- The designer facade (`packages/core/src/editor/template-designer.ts`) runs `validateOpenTemplate` 500 ms after the last change, on the main thread. `notes/performance.md` of `2026-12-03-report-template-designer` breaks down the 300-page cost: list prototype walk 332 ms, `templateFonts` 233 ms, `collectTemplateMarkers` 85 ms, outline 125 ms.
- `TreeDocumentStore` keeps an unchanged part by identity from one revision to the next.
- The tag grammar (`template-tag.ts`) parses `dx:<kind>:<path>` by character code, with no regex. The path characters are `[A-Za-z0-9_.$]`, so none of `=!<>"@` can be part of a path.
- The store has `insertFragment`, which inserts a list of blocks at a paragraph position in one transaction, with fresh ids and collaboration coverage. Paste uses it.
- `insertPageField` works only in an open header or footer scope (`docx-editor-hf.ts`). Layout paints `PAGE`, `NUMPAGES`, and `SECTIONPAGES` as page furniture.
- `template-designer.ts` has 610 lines. New designer code goes in new files, so the file stays far from the 1000-line cap.

## Goals / Non-Goals

**Goals:**

- Meet the validation budget of the `report-template-designer` delta without a worker.
- Keep the store free of template rules. The store learns no `dx:` semantics.
- Keep each new tag a plain `w:tag` string that Word keeps on save.

**Non-Goals:**

- The worker path of design D5 of the earlier change.
- A shared expression language. Comparisons and aggregates are two small fixed grammars.
- Page fields in the body. Layout paints them only as page furniture.

## Decisions

### D1. Validation reuses work by node identity

Three caches, all in `WeakMap`s keyed by tree objects, so a new revision drops what it replaced:

- **Fonts** for each part root and each unit of the tree: table, row, cell, content control, and paragraph. An edit replaces only the units on the path to the edited text, so their unchanged siblings, and the unchanged header, footer, styles, and theme parts, come from the cache.
- **Markers** for each unit of the tree: a table, a cell, and, where the frame has no table, a paragraph or a content control. The walk of a unit is kept relative to its frame (enclosing marker, depths) and placed again at each use. A row-level control checks the rows of its table around its band, so a control in a table row context is no unit. The walk inside a paragraph uses no unit, because its keywords look up their enclosing controls in place. A unit whose markers would pass the marker cap is walked in place, so the walk stops at the same marker. The outline and validation read the same per-revision result (`collectTemplateMarkers` returns the same object for the same package), so the walk runs one time for each revision.
- **The list prototype walk** becomes one walk from each outer list with a stack of the open lists, cached by the list control object. A footnote or comment reference found during the walk is attributed to every list on the stack. This removes the repeat read for each nesting level.

Task 1.1 confirms that the store keeps unchanged top-level blocks by identity. Task 1.6 found that a cache of top-level blocks alone is not enough: the sales template puts almost the whole report in one table, so an edit in the table replaced the only large block. The unit cache above fixes this.

Alternatives:

- Worker validation. Rejected for now: it needs the package bytes or a part transfer on each edit. The open issue estimates that the main-thread fix removes about 85% of the cost.
- Validate only the edited range. Rejected: structural rules, such as list nesting and duplicate keys, need the whole marker set, and a partial result could differ from a full validation.

### D2. The list table is one `insertFragment` of built nodes

A new `editor/template-designer-table.ts` builds the table as canonical nodes: `w:tbl` with `w:tblGrid` widths from the section content width, a header row with `w:tblHeader`, one `w:sdt` row band with the `dx:list` tag and title, and an optional totals row. Each body cell holds a `contentLocked` plain text `w:sdt` field. The facade inserts the nodes with one `insertFragment` at the caret. One transaction gives one undo step, fresh ids, and the existing collaboration coverage. The header labels are text node values, so serialization escapes them like any run text.

The table takes the `TableGrid` style when `styles.xml` defines it, else no style.

Alternatives:

- Run `insertTable`, then one command for each header, field, and wrap. Rejected: many undo steps, and each later command needs node ids that the earlier command made.
- A new store op `insertListTable`. Rejected: it puts template rules in the store.

### D3. Tag grammar: new kinds and an optional comparison tail

`TemplateMarkerKind` gets `sum`, `count`, `avg`, `min`, `max`, and `sys`. `parseTemplateTag` reads the path as now. For `if` and `unless`, it then reads an optional tail in a new `template-condition.ts`: one operator (longest match: `<=`, `>=`, `!=`, then `=`, `<`, `>`), then one literal. The scan is one pass by character code. A number literal is `-?digits(.digits)?`, at most 32 characters. A string literal is at most 64 code units between double quotes. The parsed marker gets an optional `comparison: { op, literal }`.

For `sys`, the name is checked against a fixed set (`now`) and never parsed as a data path.

The tag stays one plain string, so Word keeps it. An older engine reports `unknown-kind` for the new kinds and `invalid-path` for a comparison tail. Both are errors, so an old engine refuses the template and does not fill it wrong.

### D4. Aggregates read data, not the filled document

`template-fill-aggregate.ts` resolves the aggregate path from the scope chain of the marker, as a field does, and walks the data with an explicit stack and a counter. It never reads the filled document, so the order of list expansion and aggregate fill does not matter. The counter enforces `maxListElements` for each list and `maxBlocks` for the total before each step. Rounding reuses the decimal rounding of the group sums of `groupRows`, so a `dx:sum` and a `groupRows` total give the same number.

The schema key of the format is the path with `[]` after each list segment, built from the catalog types. Validation reads the catalog to check that the path reaches a list and that the item type is `number` or `currency`.

### D5. Issue time is resolved one time for each fill

`fillTemplate` reads `issuedAt` or the local clock one time, before the walk, and passes the parsed parts to every `dx:sys:now`. The format reuses `template-date-pattern.ts`. The default pattern `dd/MM/yyyy HH:mm` matches the date style of the sample reports. The schema parser accepts the key `@now` only with the `date` type. The preview fills with the clock time of the preview.

### D6. Page fields stay page furniture

The designer inserts page fields through the existing `insertPageField` command, so it inherits the header and footer rule. The fill copies field runs like any other run. Task 4.3 adds a test that fill keeps `w:fldSimple` and the `w:fldChar` sequence in a header, a footer, and a list prototype.

## Risks / Trade-offs

- [The marker cache by block identity misses when the store rebuilds a block on each edit] → Task 1.1 checks identity first. The part-level cache still removes the font and nested-walk costs.
- [Word shows long tags in the Properties dialog with no help for the grammar] → The designer writes the tags. The control title (`w:alias`) stays readable, such as `Se: valor < 0`.
- [A comparison on a float value, such as `total=0.1`, fails by binary rounding] → The docs advise `<` and `>` for computed values. Equality is exact.
- [An aggregate over a large nested list costs time in each fill] → The walk is linear and bounded by `maxBlocks`. The report benchmark measures it in task 3.8.
- [Templates with the new tags fail in an older engine] → The failure is a validation error, not a wrong report. The guide states the engine version that reads the new tags.

## Migration Plan

No migration. Existing templates keep their meaning. Archive `template-report-generation` before this change, so its specs exist when the new capabilities reference them.
