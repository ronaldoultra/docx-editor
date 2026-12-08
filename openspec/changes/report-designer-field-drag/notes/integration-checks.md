# Integration checks

Results of section 3 of `tasks.md`, recorded on 2026-12-08.

## 3.1 Repository checks

Each command ran on branch `angular-adapter` with the work of sections 1 and 2 in place.

| Command | Result |
| --- | --- |
| `bun run typecheck` | Passes for every package that declares the script. |
| `bun run lint` | 0 errors and 10 `no-unused-vars` warnings, all from earlier changes. |
| `bun run build:packages` | Passes. The declaration build prints its known notes about private shared types. None of them comes from this change. |
| `bun run test:core` | 850 pass, 0 fail, across 63 files. |
| `bun run test:angular` | 109 spec files, 1033 pass, 2 skipped, 0 fail. |

The baseline of the active change (`typed-ooxml-paragraph-editor/baseline.md`) records 0 failures. This run adds no failure and no lint error.

## 3.2 Drag fields in the example app

The browser test `drags a header field, a field into a list band cell, and a list onto the page` in `examples/angular/e2e/report-designer.e2e.ts` runs the check in Chromium. It opens the "Vendas por data" sample at `/?designer` and drags with the real pointer.

1. **A header field.** A double-click opens the header. `title` dropped at the start of the "Período" line goes there.
2. **A field into a list band cell.** A double-click puts the caret in the `VENDEDOR` cell of the `vendas` band. `dias[].vendas[].PRAZO` dropped at the end of that cell goes there as `dx:field:PRAZO`.
3. **A list onto an empty paragraph.** `formas` dropped on the empty last paragraph of the body opens the **Insert list table** dialog with `formas` chosen. **Insert** with the columns `FORMA`, `QTD`, and `TOTAL` puts the table there.

No drag showed an invalid target, and the page threw no error.

The saved template has two `dx:field:title` controls in the header, two `dx:field:PRAZO` controls, and two `dx:list:formas` tables. The designer status shows 0 errors.

The preview fills the saved template with the sample data in the report worker. The counts of three texts in the filled pages changed as follows.

| Text | Before | After | Reason |
| --- | --- | --- | --- |
| `Vendas por data` (the title) | 1 | 2 | The header shows the title twice. |
| `À vista` (a payment term) | 1 | 7 | Each sale row shows its term. |
| `Dinheiro` (a payment form) | 1 | 2 | The second `formas` table lists the forms again. |

The test passes with the other five tests of `report-designer.e2e.ts`.

### Findings

- An entry drags only when it is available at the caret (task 2.2). With the caret in the header, `dias[].vendas[].PRAZO` is unavailable, so it does not drag onto the `vendas` band. The person must click in the band first. The guide now says this.
- 16 tests of `examples/angular/e2e/text-blocks.e2e.ts` fail for a reason outside this change. They wait for the `text-block-status` element, which commit `4423169a` removed from `examples/angular/src/app/app.component.ts` before this change started. The autoscroll test of task 2.6 does not read it, and it passes.
