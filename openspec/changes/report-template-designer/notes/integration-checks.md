# Integration checks

This file records the run of task 8.1.

## Run

The run was on 2026-12-03 at commit `213178fd`, with Bun 1.4.4 and Node.js 22.22.2 on Windows 11.

| Command | Result |
| --- | --- |
| `bun run typecheck` | Passes for `@docx-editor.dev/angular` and the Angular example. |
| `bun run lint` | 0 errors, 10 warnings (`no-unused-vars` in existing files). |
| `bun run build:packages` | Passes. |
| `bun run test:core` | 602 pass, 0 fail, in 46 files. |
| `bun run test:angular` | 104 files; 964 pass, 2 skipped, 0 fail. |
| `openspec validate report-template-designer --strict` | Valid. |

The first lint run gave 11 warnings. One was an unused `signal` import in `marker-inspector.component.spec.ts`, from task 6.4 of this change. The run removed it. The other 10 warnings are in files that this change did not add.

## Comparison with the baseline

The active change records its baseline in `openspec/changes/typed-ooxml-paragraph-editor/baseline.md`. The latest record there is not clean: `bun run lint` reports 98 problems with 43 errors. This run has no lint errors, and every other command passes. No command shows a new failure.

The previous run, for `template-report-generation` task 8.1, gave 466 core passes and 911 Angular passes. Since that run, the counts grew by 136 core tests and 53 Angular tests. Both runs have 0 failures.

## Browser tests

Task 8.1 does not list `bun run test:e2e:angular`. A run for task 7.1 gave 36 passes and 16 failures. All 16 failures are in `examples/angular/e2e/text-blocks.e2e.ts`. They look for `data-testid="text-block-status"`, which the example no longer renders. The same 16 failures show in the run of `template-report-generation`. The designer tests (`report-designer.e2e.ts`) pass with and without zone.js.
