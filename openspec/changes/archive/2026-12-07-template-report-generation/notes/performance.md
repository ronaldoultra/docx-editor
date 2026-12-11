# Performance

This file records the benchmark of tasks 4.1 and 4.2.

## Benchmark

`scripts/benchmark-report-template.mjs` builds fictional flat data, prepares it with `attachRows` and `groupRows`, fills `template-sales-by-date.docx`, and exports the result with `exportPdf`. It reads `@docx-editor.dev/core` from `packages/core/dist`, so build the packages first:

```bash
bun run build:packages
node scripts/benchmark-report-template.mjs --sales 5000 --products 3 --days 25 --out <directory>
```

The phases are:

- `data`: `attachRows` and `groupRows`.
- `fill`: `fillTemplate`, which includes the read of the template and the write of the filled package.
- `pdf`: `exportPdf` with the packaged fonts, which includes layout and paint.

All times are from one run on Node.js 22.22.2, Windows 11, Intel Core i7-13650HX (20 threads), 32 GiB RAM. The runs were on the main thread, not in a worker.

## Task 4.1: before the fixes

5,000 sales with 3 products each, on 25 dates. The filled report has 365 pages.

| Phase | Time |
| --- | --- |
| `data` | 0.04 s |
| `fill` | 1,620.77 s |
| `pdf` | 113.78 s |
| Total | 1,734.58 s |

Smaller runs show that fill grew with the square of the report length:

| Sales | `fill` | `pdf` | Pages |
| --- | --- | --- | --- |
| 200 (5 dates) | 3.11 s | 4.51 s | 15 |
| 500 | 15.35 s | 8.53 s | 38 |
| 1,000 | 56.99 s | 15.52 s | 74 |

## Causes

A CPU profile of the fill showed three costs that grew with the document on each op:

- **Identity scan.** Each `expandRepeatingSection` created a clone identity allocator, and the allocator read every node of the part to find the `w14:paraId` and control `w:id` values in use. Fill expands one product list for each sale. This was 53% of the fill time. The dense control id search also started again at 1 for each allocator.
- **Marker cleanup order.** Cleanup removes each `dx:` control and keeps its content, in post-order. The first date item was unwrapped before the controls of the second date were removed, so each later removal copied a list content that had grown to thousands of rows. One run with 1,000 sales copied 43 million children.
- **Merge check.** The `w:vMerge` safety check of each expansion read every row of the table to find the row after the item.

The design expected a different cause: many `setContentControlValue` ops in one transaction. The profile does not show that. Value writes cost a constant amount for each op.

## Task 4.2: fixes

- The part index in `ooxml-edit.ts` keeps the identities in use (`part-identities.ts`). The first request reads the part once. After that, each edit adds the identities of the nodes it introduces. The sets only grow, so they are a superset of the identities in the part, which is safe for allocation. The dense control id frontier is kept on the same record.
- `markerControlIds` orders the cleanup by nesting level, the deepest level first.
- The merge check climbs from the last row of the item to the next row and does not read the whole table.
- `contentControlPropertiesOf` caches its result for each `w:sdtPr` element. Lock and binding checks read the properties of every enclosing control on each op.

The filled DOCX of the 5,000-sale run is byte-identical before and after the fixes. The PDFs differ only in `CreationDate` and the file ID.

## Task 4.2: after the fixes

5,000 sales with 3 products each, on 25 dates, 365 pages:

| Phase | Before | After |
| --- | --- | --- |
| `data` | 0.04 s | 0.04 s |
| `fill` | 1,620.77 s | 53.84 s |
| `pdf` | 113.78 s | 95.48 s |
| Total | 1,734.58 s | 149.35 s |

The fill now grows close to linearly: 1,000 sales take 6.86 s and 2,000 sales about 15 s. The target of 10 seconds is not met. See "Report benchmark misses the 10-second target" in `open-issues.md`.
