# Integration checks

## Task 4.2

The designer test ids did not change, so the example page and `report-designer.e2e.ts` need no update. The four designer tests pass.

`content-control-exit.e2e.ts` failed before this change. Its tests typed into a new field, but since commit `6433bbfd` a field that the designer inserts is content-locked, and since commit `d35e74df` an empty field shows its name. The tests now check that behavior: the caret lands after the field, and text typed at its trailing edge goes beside it. The three tests pass.

A run of `bun run test:e2e:angular` gives 41 passes and 16 failures. All 16 failures are in `examples/angular/e2e/text-blocks.e2e.ts`. They look for `data-testid="text-block-status"`, which commit `4423169a` removed from the example. The same 16 failures show in the runs of `report-template-designer` and `template-report-generation`. This change did not cause them.

## Task 5.1

Each command of the verify set passes:

| Command                                                    | Result                            |
| ---------------------------------------------------------- | --------------------------------- |
| `bun run typecheck`                                        | Passes                            |
| `bun run lint`                                             | Passes                            |
| `bun run build:packages`                                   | Passes                            |
| `bun run test:core`                                        | 835 passes, 0 failures            |
| `bun run test:angular`                                     | 109 files, 1017 passes, 2 skipped |
| `openspec validate report-designer-editor-parity --strict` | Valid                             |

Two results needed a second run:

- `bun run typecheck` reports `TS2307` for each `@docx-editor.dev/core` import when it runs before `bun run build:packages`, because the Angular package reads the core declarations from `dist`. After the build, it passes.
- In one full run of `bun run test:angular`, the `loading.spec.ts` test "the in-flow screen also stays the same element, so its spinner keeps turning" failed. It passes alone and in the next full run. This change does not touch the loading screen.
