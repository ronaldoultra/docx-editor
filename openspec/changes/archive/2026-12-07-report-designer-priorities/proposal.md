# Proposal

## Why

The report designer of `2026-12-03-report-template-designer` makes and previews templates, but four gaps block real business reports:

- Live validation blocks the main thread for about 550 ms after each edit on a 300-page template, and the 50 ms limit of design D5 is passed at 15 pages already (`notes/open-issues.md` of that change).
- A list table takes many steps: insert the table, type each header, insert one field for each column, then wrap the row as a list.
- A template cannot compute a total or test a value. The host must put every sum and every flag in the data, as `sales-simplified.json` does with `totals`.
- The designer has no page number, total pages, or issue time in its field list, although every report footer needs them.

This change fixes these gaps, in this order of priority.

## What Changes

**1. Cheaper live validation**

- Validation and the marker outline walk each node one time for each edit, not one time for each level of list nesting.
- The font list is computed again only for parts that changed.
- The marker outline and validation share one marker walk for each revision.
- The results do not change. Only the cost changes.

**2. List table wizard**

- A new designer action inserts a complete list table at the caret: a header row with labels, one row band `dx:list` with one field marker for each chosen column, and an optional totals row.
- The action is one undo step.
- A new **Insert list table** dialog in `<docx-report-designer>`, and a new chrome slot `report.insertListTable`.

**3. Aggregates and comparisons**

- New marker kinds `dx:sum`, `dx:count`, `dx:avg`, `dx:min`, and `dx:max`. Each kind computes one value over the items of a list at fill time. The value uses the format of the item field in the schema.
- `dx:if` and `dx:unless` accept a comparison after the path: `=`, `!=`, `<`, `<=`, `>`, `>=` with a number, a quoted string, `true`, or `false`. For example, `dx:if:valor<0` or `dx:unless:status="CANCELADA"`.
- The **Fields** pane inserts aggregates. The marker inspector edits the aggregate kind and the comparison.
- A template that uses these tags needs this engine version. An older engine reports `unknown-kind` or `invalid-path`.

**4. System fields**

- A new marker kind `dx:sys:now` shows the time of the fill. All of its occurrences in one fill show the same value. The schema key `@now` gives its date pattern.
- The **Fields** pane gets a **System** group: **Page number**, **Total pages**, and **Issue time**. Page number and total pages insert, in a header or a footer, the Word `PAGE` and `NUMPAGES` fields that layout already paints. The fill keeps these fields as they are.

**Out of scope**

- Aggregates inside `{{ path }}` keywords, and expressions that combine paths, such as `a + b` or `a > b`.
- Totals per page ("carried forward"), and a group header that repeats when a group breaks across pages.
- The worker path of design D5. This change measures again after the main-thread work, and records the result.
- Drag and drop from the **Fields** pane.

## Capabilities

### New Capabilities

- `report-template-aggregates`: the `dx:sum`, `dx:count`, `dx:avg`, `dx:min`, and `dx:max` markers, their scope, their value rules, their format, and their validation.
- `report-template-comparisons`: the comparison form of `dx:if` and `dx:unless`, its grammar, its evaluation, and its validation.
- `report-system-fields`: the `dx:sys:now` marker, the `@now` schema key, and how the fill treats the `PAGE` and `NUMPAGES` fields.

### Modified Capabilities

- `report-template-designer`: adds a validation cost budget, the list table action, and the insertion of aggregates and system fields.
- `angular-report-designer`: adds the **Insert list table** dialog, the aggregate and **System** entries of the **Fields** pane, and the comparison and aggregate editors of the marker inspector.

The tag grammar and the fill rules live in `report-template-model` and `report-template-fill` of the change `template-report-generation`, which is not archived. So this change adds new capabilities for the new tags and does not modify those specs. Archive `template-report-generation` first.

## Impact

- `packages/core/src/template/`: the tag grammar (`template-tag.ts`), validation (`template-validate.ts`, `template-markers.ts`, `template-fonts.ts`), the fill (`template-fill-story.ts`, new `template-fill-aggregate.ts` and `template-condition.ts`), and the schema parser (`template-schema.ts`).
- `packages/core/src/editor/`: the designer facade (`template-designer.ts`, new `template-designer-table.ts`), the outline, design view labels, and the `report` chrome group.
- `packages/angular/src/lib/report-designer/`: the new dialog, the **Fields** pane, and the marker inspector.
- `packages/core/src/i18n/en.json` and `pt-BR.json`: new strings.
- `docs/guides/report-templates.mdx`, `scripts/benchmark-template-validation.mjs`, and the example page in `examples/angular`.
- The new chrome slot `report.insertListTable` adds to the public `ChromeSlotId`. No breaking changes to existing tags. No new dependencies.
