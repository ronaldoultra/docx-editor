# Tasks

## 1. Move the shared code out of the lane

- [x] 1.1 Move `automation/diagnostic-vocabulary.ts` and `automation/diagnostic-hints.ts` to `packages/core/src/contracts/diagnostics/` (design D1). Update the imports in `contracts/diagnostics.ts`.
- [x] 1.2 Move `automation/diagnostic-context.ts`, `automation/diagnostics.ts`, and `automation/target-removed.ts` to `packages/core/src/editor/diagnostics/`. Copy the `ChangeTrackingRefusal` union into `diagnostics.ts` (design D2). Verify that the moved files import nothing from `automation/`.
- [x] 1.3 Move `automation/revision-date.ts` to `packages/core/src/store/store/revision-date.ts` (design D3). Update `paginated-surface.ts` and `docx-editor-review-writes.ts`.
- [x] 1.4 Replace each `@docx-editor.dev/core/automation` import in `editor-diagnostics.ts`, `diagnostic-codes.ts`, `editor-performance.ts`, and `editor-session.ts` with a relative import (design D4). Also update `document-open-failure.ts`. Verify that `grep -rn "core/automation\|\.\./automation/" packages/core/src --include=*.ts` returns only files in `editor/automation-host.ts`, `editor/editor-preview*.ts`, `editor/index.ts`, and the lane itself.

## 2. Remove the editor automation adapters

- [x] 2.1 Delete `editor/automation-host.ts`, `editor/editor-preview.ts`, `editor/editor-preview-port.ts`, and `editor/editor-automation-registry.ts`. Also delete `editor/editor-preview-display.ts`, which only `editor-preview.ts` imports. Remove `registerEditorPreviewHost`, `endEditorPreview`, and `registerEditorAutomation` from `editor/docx-editor.ts`. Verify that `bun run build:packages` passes.
- [x] 2.2 Remove the automation exports from `editor/index.ts`: `BROWSER_AUTOMATION_CAPABILITIES`, `createBrowserAutomationHost`, `BrowserAutomationHost`, `HistoryGroupRun`, the `Automation*` types, the preview exports, and the `reportAutomation*` reporters. Keep `ReviewDiagnosticCode` and `ReviewOperation` exports, from their new path. Verify that `bun run build:packages` passes.
- [x] 2.3 Remove `automationFrames` and `AutomationHistoryFrames` from `editor-history-groups.ts`. Delete `editor-history-group-registry.ts` and `editor-compare-engine-registry.ts`, which have no other users. Keep `automationWriteRefusal`, because replace-all uses it (design D6). Verify with a search that no file names the removed members.
- [x] 2.4 In `editor-diagnostics.ts`, remove the automation scope, the automation reporter, and `automationDepth`. Verify that `bun run build:packages` passes.
- [x] 2.5 Remove the preview code that task 2.1 left without a user. In `refresh-write-guard.ts`, remove the preview guard: `setPreviewWriteGuard`, `previewAllows`, `PREVIEW_WRITE_REFUSAL`, `refreshGuardSet`, and `writeBlockReason`. Remove the preview checks in `compare-documents-state.ts` and `replace-document-command.ts`. Remove the codes `edit.preview-active`, `edit.preview-unsupported`, `edit.preview-composing`, and `edit.preview-diverged`, and their rows in `docs/guides/diagnostics.mdx`. Remove the i18n key `editor.previewContent`, and the `.docx-preview-surface`, `[data-docx-previewing]`, and `.docx-ai-selection-preview` CSS. Verify that `bun run build:packages`, `bun run lint`, and `bun run i18n:validate` pass, and that a search finds none of the removed names.

## 3. Remove the automation origin and the agent identity

- [x] 3.1 Remove `'automation'` from `EditRejectionOrigin` in `contracts/diagnostics.ts` and from `SessionEditOrigin` in `editor-session.ts`. Remove the `automationEdits` counter and the `'automation'` value of `FailureStage`. Verify that `bun run build:packages` passes.
- [x] 3.2 Remove `'agent'` from the identity `role` in `collaboration/index.ts`. Remove the `role` field if no other value remains and no code reads it. Verify that `bun run build:packages` passes.
- [x] 3.3 Add a comment to `ORIGIN_IDS.mutationAgent` in `store/registry/frozen-ids.ts` that marks it reserved and not emitted (design D5). Verify that `grep -rn "mutationAgent" packages/core/src` finds only `frozen-ids.ts`. (Task 3.2 removed the last reader, in the lane's `server-host.ts`.)
- [x] 3.4 Do this task after 4.1. Until then, the lane imports `TARGET_REMOVED` from `editor/diagnostics/target-removed.ts` and emits three of the codes below, so the build fails without it. Search for diagnostic codes that only automation emitted. Remove a code only when no editor path emits it. Update `docs/guides/diagnostics.mdx` to match and remove its automation origin, `automationEdits`, `automation` stage, and `editor-api` text. Verify that each removed code has no match in `packages/core/src`.
  - The first search found no live emitter for these codes: `edit.tracked-operation-unsupported`, `edit.tracking-mode-unsupported`, `edit.tracking-author-required`, `edit.tracking-unsupported-host`, `edit.comment-author-required`, `edit.comment-author-mismatch`, `edit.tracked-deleted-text-only`, `edit.tracked-own-pending-change`, `edit.field-unsupported`, `edit.field-result-unsupported`, `edit.style-not-defined`, `edit.no-styles-defined`, and `edit.read-after-commit`.
  - In `STORE_EDIT_CODES` in `editor/diagnostics/diagnostics.ts`, only the lane writes these reasons: `automation-structural-tracking-unsupported`, `TARGET_REMOVED`, `no-such-story`, `cell-not-in-story`, `deleted-table-object`, `missing-parent-table`, `missing-table-story`, `no-document`, `refresh-in-progress`, `comment-author-mismatch`, `field-unsupported`, `field-result-range-unsupported`, `style-not-defined`, `no-styles-defined`, and the four `ChangeTrackingRefusal` kinds. Remove them, the `ChangeTrackingRefusal` type, and `target-removed.ts`.
  - The `history.*` and `custom-node.*` codes and `review.stale-revision` look unused to a literal search, but template strings and `REVIEW_CODES` emit them. Keep them.
  - The docs rows of live codes that named the removed API (`createServer` limits, `insertOoxml`, `resolve()`, `ContentControl.cannotEdit`, `InvalidObjectPath`, and the editing API) now describe the editor. Task 3.5 rewrites the matching hints.
- [x] 3.5 Rewrite the hints in `contracts/diagnostics/diagnostic-hints.ts` that name an API the packages no longer export: the `createServer` limits of the seven open limit codes and `open.invalid-limits`, and `edit.tracking-required`, `edit.ooxml-unsupported`, `edit.operation-unsupported`, `edit.invalid-argument`, `review.retained-structure`, and `review.locked-content`. Change the "Existing diagnostic codes keep their meaning" requirement in `specs/core-editing-entry-points/spec.md` so a hint can change for this reason only. Align the matching rows in `docs/guides/diagnostics.mdx`. Verify that a search of the hints finds no `createServer`, `insertOoxml`, `cannotEdit`, `resolve()`, `acceptAll()`, "editing API", "runtime", or "member".

## 4. Delete the lane and its subpath

- [x] 4.1 Delete `packages/core/src/automation/`. Remove `./automation` from `packages/core/package.json` `exports`, the `automation` entry and alias from `packages/core/tsup.config.ts`, and the path alias from `packages/core/tsconfig.json`. Also remove `automation` from `NEUTRAL_LANES` in `scripts/check-lane-boundaries.mjs` and the `automation/plan.ts` line cap from `.oxlintrc.json`. Verify that `bun run build:packages` passes and that `packages/core/dist/automation.js` is not produced.
- [x] 4.2 Update `docs/architecture/production-engine-packages.md`: remove the `automation` row and paragraph, remove `automation` from the `editor` edges, and update the DOM-free lane list. Verify that the table matches the lane imports.
  - The DOM-free lane list now names `export` in place of `automation`, to match `NEUTRAL_LANES` in `scripts/check-lane-boundaries.mjs`.
- [x] 4.3 Remove `automation/` from the `core` row of the package table in `AGENTS.md`. Verify that `AGENTS.md` does not name the lane.
- [x] 4.4 Add a breaking-change entry to `packages/core/CHANGELOG.md` that lists the removed subpath and exports. Verify that the entry names each export from proposal "What Changes".
  - `SessionEditOrigin` is not exported, so the entry names only its public effect, the `automationEdits` counter of `SessionActivity`.
- [x] 4.5 Update the `core` API snapshots with `node scripts/api-extractor.mjs --package @docx-editor.dev/core --local`, then check them without `--local`. Verify that the snapshot diff removes only automation exports (`git diff --stat` plus a `grep` for the removed names).
  - Commit `56a9dea8` deleted `scripts/api-extractor.mjs` and the `docs/api/` snapshots, so this step has no snapshot to update. In its place, a search of `packages/core/dist` after `bun run build:packages` finds none of the removed export names, diagnostic codes, or `'automation'` and `'agent'` values.
- [x] 4.6 Run `bun run lint`. If `scripts/check-max-lines-caps.mjs` reports cap drift for `paginated-surface.ts` or another file, lower its cap in `.oxlintrc.json`. Verify that `bun run lint` passes.

## 5. Update the other specs

- [x] 5.1 In `openspec/changes/typed-ooxml-paragraph-editor/deferred-features.md`, change "Editor API, plugins, and MCP expansion" from deferred to out of scope. Update the automation text in `design.md` and `baseline.md`. Verify with `openspec validate typed-ooxml-paragraph-editor --strict`.
- [x] 5.2 Add a note that withdraws the agent and automation requirements to the affected specs of `peer-to-peer-yjs-collaboration-demo`, `typed-revisions-and-comments`, `typed-content-controls`, `sub-frame-large-document-typing`, and `full-document-yjs-collaboration` (design D7). Verify that `openspec validate <change>` gives the same result as before for each change.
  - The note is an HTML comment above the first `## ` header. Plain text there adds an `openspec validate` warning, because archive does not carry it into the main spec. The comment keeps each result the same.
  - The note is in nine files: `headless-collaboration-client` and `yjs-collaboration-session` of `peer-to-peer-yjs-collaboration-demo`, `revision-model` of `typed-revisions-and-comments`, `content-control-layout-and-lock` of `typed-content-controls`, `large-document-typing-acceptance`, `semantic-paragraph-layout`, and `staged-typing-presentation` of `sub-frame-large-document-typing`, and `collaboration-server-runtime` and `full-document-yjs-replication` of `full-document-yjs-collaboration`.
  - `typed-revisions-and-comments` failed `openspec validate` before this task, and it fails with the same output after it.

## 6. Integration checks

- [x] 6.1 Run `bun run typecheck`, `bun run lint`, `bun run build:packages`, `bun run test:angular`, and `bun run i18n:validate`. Verify that each passes, or matches the non-clean baseline of the active change.
  - All five pass: `bun run typecheck`, `bun run lint` (0 errors), `bun run build:packages`, `bun run test:angular` (717 of 717 specs), and `bun run i18n:validate`.
  - `bun run check:lane-boundaries` cannot start on Windows, because `spawnSync('bunx')` fails with `ENOENT`. This is older than this change. Each DOM-free lane compiles without errors when you run `bunx tsc --noEmit -p src/<lane>/tsconfig.json` in `packages/core`.
- [x] 6.2 Run `openspec validate remove-automation-lane --strict`. Verify that it passes.
- [x] 6.3 Run `grep -rnE "automation|editor-api" packages --include=*.ts | grep -v CHANGELOG`. Verify that each match is unrelated to the removed lane (for example, a comment about a different meaning), and fix any that is not.
  - The comments that described the removed lane, the editor API, or agent and LLM callers now describe the editor. Two matches stay: `output/semantic-paint.ts` means browser test automation, and `store/registry/frozen-ids.ts` names this change to explain the reserved id.
  - Design D6 left the names to this task. `PaginatedSurface.applyAutomationOps` is now `applyCommandOps`, `automationWriteRefusal` is now `commandWriteRefusal`, the `automation` commit option is now `ungrouped`, and the `Automation*` table types in `table-authoring-plan.ts` are now `TableMutation`, `TableRead`, `TableCellRead`, and `TableStoryReads`. The changelog entry names the public rename.
  - Three helpers had no user after the lane went, so they are deleted: `publicRefusal` in `editor/diagnostic-codes.ts`, `commentBodyModelText` in `store/store/review-text.ts`, and `layout/paragraph-direction-inheritance.ts`.
  - Follow-up: no code emits the `authorTable` op now, because only the lane built it. Design non-goals forbid a `TreeDocOp` change here, so a later change must remove it.
- [x] 6.4 Build `examples/angular` and open it with `bun run dev`. Verify that a document loads, accepts typing, and saves.
  - The check ran through `bun run test:e2e:angular` after the example build. Commit `21aae9bc` deleted `packages/core/src/editor/__tests__/fixtures/sample.docx`, which the e2e tests load, so the fixture was restored from git for the run and deleted after it.
  - All 30 tests in `editor.e2e.ts` and `composed.e2e.ts` pass, with and without zone.js. They cover the load, typing, and save with reopen.
  - The 16 tests in `text-blocks.e2e.ts` fail before and after this change. They wait for a `text-block-status` element that commit `4423169a` removed from the example.

## Workflow follow-up

- Archive the change with `/opsx:archive` after review.
