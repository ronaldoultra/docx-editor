# Performance

This file records the validation benchmark of task 3.7.

## Benchmark

`scripts/benchmark-template-validation.mjs` builds fictional sales data, fills `template-sales-by-date.docx` with `markers: 'keep'`, and opens the filled report in a tree session. The filled report is a large template that still holds its `dx:` controls. The script then times the designer facade as it runs after each edit: one text edit, then `validateOpenTemplate` with `sales-by-date.schema.json`, then `templateMarkers`. The validation delay is 0 ms, so the time includes one 0 ms timer.

The script reads `@docx-editor.dev/core` from `packages/core/dist`, so build the packages first:

```bash
bun run build:packages
node scripts/benchmark-template-validation.mjs --sales 4100 --runs 10 --pdf
```

With `--pdf`, the script also exports the report once to count its pages.

All times are from one run on Node.js 22.22.2, Windows 11, Intel Core i7-13650HX (20 threads), 32 GiB RAM, on the main thread.

## Task 3.7: results

4,100 sales with 3 products each, on 25 dates. The filled report has 300 pages and is 1,685 KiB.

| Measure                              | Median     | Max      |
| ------------------------------------ | ---------- | -------- |
| `validateOpenTemplate` after an edit | 549.7 ms   | 783.6 ms |
| `templateMarkers` after an edit      | 126.2 ms   | 206.0 ms |
| First validation (cold part index)   | 1,681.8 ms |          |

Validation reports one error: `too-many-markers`. The report holds more than `MAX_TEMPLATE_MARKERS` (10,000) controls, so the marker walk stops at the cap. A template that a person designs holds far fewer markers. The cost of this test comes mostly from the size of the document, not from the number of markers (see the next table).

A smaller report of 200 sales (15 pages) takes 66.1 ms for each validation, so the 50 ms limit is passed already at 15 pages.

## Where the time goes

A Bun script timed each step of the validation over the same 300-page report. It imports the source, not `dist`. Times are medians of 12 runs, each after one edit:

| Step                                                          | Time   |
| ------------------------------------------------------------- | ------ |
| `collectTemplateMarkers` (stops at 10,000 markers)            | 85 ms  |
| `templateFonts` (walks every part)                            | 233 ms |
| List prototype walk of `unsupportedElementIn`                 | 332 ms |
| `validateTemplatePackage` (all rules, with or without schema) | 652 ms |
| `validateDesignedTemplate` (with problem positions)           | 704 ms |
| `templateOutline`                                             | 125 ms |

The schema match costs almost nothing: validation with and without the schema takes the same time. Two steps grow with the size of the document:

- **The list prototype walk.** For each `dx:list`, validation walks the whole content of the control to find footnotes and comments. With `markers: 'keep'`, a list holds every filled item, and nested lists hold parts of the same content again. So the walk reads the document once for each level of list nesting.
- **`templateFonts`.** Each validation walks every part again to list the fonts, although an edit of text does not change them.

The time is over the 50 ms limit of design D5. See "Live validation is slow on a large template" in `open-issues.md`.
