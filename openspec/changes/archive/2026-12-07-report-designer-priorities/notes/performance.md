# Performance

This file records the measurements of task group 1, "Cheaper live validation".

## Task 1.1: block identity after a text edit

Design D1 caches the markers of each top-level block in a `WeakMap` keyed by the block object. The cache helps only when a text edit keeps the other top-level blocks of the body as the same objects.

`packages/core/src/store/__tests__/block-identity.test.ts` checks this through `TreePackageStore.transact` and `currentPackage()`:

- An edit of a body paragraph replaces only that paragraph. Every other child of `w:body` is the same object in the next revision.
- An edit in a nested row band (`dx:list:vendas` inside `dx:list:dias`) replaces only the table that holds the bands.
- An edit in a block content control replaces only that control.
- Every part other than the main document part is the same object in the next revision.

Result: the store keeps unchanged top-level blocks by identity. The fallback to a part-level cache is not necessary. Task 1.6 later made the caches finer than the top-level block (see below).

## Task 1.6: validation budget

`node scripts/benchmark-template-validation.mjs --budget` measures the two reference reports and exits with code 1 when a median is above its limit. Run `bun run build:packages` first. Machine and method are the same as in `notes/performance.md` of `2026-12-03-report-template-designer`: Node.js 22.22.2, Windows 11, Intel Core i7-13650HX, 10 runs. The edit is in the "Número" header cell of the report table.

| Report                 | Before (median) | After (median) | Limit  | Result |
| ---------------------- | --------------- | -------------- | ------ | ------ |
| 200 sales, 15 pages    | 66.1 ms         | 17.9 ms        | 50 ms  | pass   |
| 4,100 sales, 300 pages | 549.7 ms        | 38.9 ms        | 100 ms | pass   |

`templateMarkers` after an edit on the 300-page report: 126.2 ms before, 56.7 ms after. The outline is not part of the budget.

### First attempt: top-level block caches

With caches for each top-level block only, the 300-page report took 274.2 ms (median). The sales template puts almost the whole report in one top-level table: 85,616 of the 85,854 body nodes on the 15-page report. An edit in the table replaced that one block, so the block caches missed. A Bun script timed each step from the source, medians of 12 runs:

| Step                                  | Edit in the large table | Edit outside it |
| ------------------------------------- | ----------------------- | --------------- |
| `collectTemplateMarkers`              | 122 ms                  | 4 ms            |
| `templateFonts`                       | 180 ms                  | 0.1 ms          |
| List prototype check                  | 1.8 ms                  | 1.8 ms          |
| Other rules and problem positions     | about 6 ms              | about 6 ms      |
| `templateOutline` (not in the budget) | 89 ms                   | 91 ms           |

### Final caches: units of the tree

The caches now key on each unit of the tree: tables, cells, paragraphs, and content controls for the markers, and the same kinds plus rows for the fonts (design D1). An edit walks again only the units on the path to the edited text. The same script, with the edit in the large table:

| Step                                  | Time       |
| ------------------------------------- | ---------- |
| `collectTemplateMarkers`              | 43 ms      |
| `templateFonts`                       | 0.1 ms     |
| List prototype check                  | 2.3 ms     |
| Other rules and problem positions     | about 7 ms |
| `templateOutline` (not in the budget) | 92 ms      |

The budget passes, so the issue "Live validation is slow on a large template" of `2026-12-03-report-template-designer` is closed. The outline still costs about 57 ms after an edit on the 300-page report. It runs on the main thread after each change, and it has no budget.

## Task 3.8: totals from aggregates

The "Sales by date" template now computes its totals with `dx:count` and `dx:sum`, and `groupRows` no longer sums `QTD` and `TOTAL`. The filled document of the fixture data has the same 35 table rows, with the same day totals and grand total, and no fill warning.

`scripts/benchmark-report-template.mjs --sales 1000 --runs 3`, on the same machine as the earlier report benchmark. The "before" run used the earlier template, schema, and data preparation.

| Phase  | Before (`totals` in the data) | After (`dx:sum`) |
| ------ | ----------------------------- | ---------------- |
| `fill` | 6.23 s                        | 6.50 s           |
| `pdf`  | 7.86 s                        | 7.71 s           |
| Pages  | 74                            | 74               |

The times are medians of three runs. The fill times of single runs went from 5.78 s to 6.76 s, so the difference is in the noise. Each aggregate walk is linear in the values that it reads: the grand total reads each sale one time, and each day total reads the sales of its day.
