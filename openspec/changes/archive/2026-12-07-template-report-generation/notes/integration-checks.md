# Integration checks

This file records the run of task 8.1.

## Run

The run was on 2026-12-02 at commit `8102a623`, with Bun 1.4.4 and Node.js 22.22.2 on Windows 11.

| Command | Result |
| --- | --- |
| `bun run typecheck` | Passes for `@docx-editor.dev/angular` and the Angular example. |
| `bun run lint` | 0 errors, 10 warnings (`no-unused-vars` in existing files). |
| `bun run build:packages` | Passes. |
| `bun run test:core` | 466 pass, 0 fail. |
| `bun run test:angular` | 96 files; 911 pass, 2 skipped, 0 fail. |
| `openspec validate template-report-generation --strict` | Valid. |

## Comparison with the baseline

The active change records its baseline in `openspec/changes/typed-ooxml-paragraph-editor/baseline.md`. The latest record there is not clean: `bun run lint` reports 98 problems with 43 errors. This run has no lint errors, and every other command passes. No command shows a new failure.

The baseline counts come from the root `bun test`, before the project split its tests into `test:core` and `test:angular`. So the test counts of this run do not compare one to one with the baseline counts. Both runs have 0 failures.

## Browser tests

Task 8.1 does not list `bun run test:e2e:angular`. A run for task 7.3 gave 34 passes and 16 failures. All 16 failures are in `examples/angular/e2e/text-blocks.e2e.ts`. They look for `data-testid="text-block-status"`, which commit `4423169a` removed from the example. The report tests (`report-example.e2e.ts` and `report-worker.e2e.ts`) pass. This change did not cause these failures.
