# Design

## Context

See `proposal.md` for the reason. The `automation` lane (`packages/core/src/automation/`) is a DOM-free lane. It depends on `store`, `collaboration`, `layout`, `export`, and `contracts`. Outside the lane, only `contracts/diagnostics.ts` and twelve files in `packages/core/src/editor/` import it. No adapter or example imports it.

The editor imports the lane for three reasons:

1. **Browser automation host and preview.** `automation-host.ts`, `editor-preview.ts`, `editor-preview-port.ts`, and `editor-automation-registry.ts` adapt a live editor to the lane. `docx-editor.ts` registers them. Only automation uses them.
2. **Shared diagnostics.** `diagnostic-vocabulary.ts`, `diagnostic-hints.ts`, `diagnostic-context.ts`, and `diagnostics.ts` hold the diagnostic code tables, `createDiagnosticEmitter`, `countBucket`, `byteSizeBucket`, and `openDiagnosticCode`. The interactive editor uses them for its own diagnostics. `diagnostics.ts` also imports `target-removed.ts` and one type from `change-tracking.ts`.
3. **Revision dates.** `revision-date.ts` gives `revisionDateNow` to `paginated-surface.ts`, `docx-editor-review-writes.ts`, and the preview port.

## Goals / Non-Goals

**Goals:**

- Delete the lane and every editor path that exists only for it.
- Keep interactive diagnostics and revision dates exactly as they are.
- Keep the lane DAG in `docs/architecture/production-engine-packages.md` true.

**Non-Goals:**

- No change to the tree store write path, `TreeDocOp`, or collaboration replication.
- No removal of review, comments, tracked changes, or content-control features. They stay as interactive features.
- No rename of diagnostic codes, including codes that only automation emitted. Unused codes are removed only when no path can emit them.

## Decisions

### D1. Move the shared diagnostics into a new `editor/diagnostics/` folder

`packages/core/src/editor/diagnostics/` receives `diagnostic-vocabulary.ts`, `diagnostic-hints.ts`, `diagnostic-context.ts`, `diagnostics.ts`, and `target-removed.ts`.

`contracts/diagnostics.ts` re-exports types from the vocabulary and the hints. `contracts` cannot depend on `editor`. So the type-only files go to `contracts`: `diagnostic-vocabulary.ts` and `diagnostic-hints.ts` move to `packages/core/src/contracts/diagnostics/`. `diagnostic-vocabulary.ts` imports one type (`CollaborationFailureCode`) from `collaboration`. The DAG already gives `contracts` a type-only edge to `collaboration`, so the move adds no edge.

`diagnostic-context.ts`, `diagnostics.ts`, and `target-removed.ts` hold runtime code that uses `store`. They move to `editor/diagnostics/`, because `editor` already depends on `store`.

Alternative: keep a small `diagnostics` lane. Rejected, because a new lane needs a new DAG row and tsconfig for code with one consumer.

### D2. Copy `ChangeTrackingRefusal` into `diagnostics.ts`

`diagnostics.ts` maps the refusal kinds to codes. The type is a string-literal union. Copy it next to its only remaining user. Delete `change-tracking.ts` with the lane, because it depends on `operations.ts` and `plan.ts`.

### D3. Move `revisionDateNow` to `store`

`revision-date.ts` has 8 lines and no imports. Both `editor` and a possible future headless writer need it. Put it in `packages/core/src/store/store/revision-date.ts`. `store` is DOM-free, and the function uses only `Date`.

### D4. Replace the `@docx-editor.dev/core/automation` self-import with relative imports

`editor-diagnostics.ts`, `diagnostic-codes.ts`, `editor-performance.ts`, and `editor-session.ts` import the lane through its package name. Change them to relative imports of the new files, so no file names the removed subpath.

### D5. Keep `ORIGIN_IDS.mutationAgent` as a reserved frozen id

`store/registry/frozen-ids.ts` freezes origin ids, and `ALL_FROZEN_IDS` feeds an immutability and uniqueness gate. `store/conformance/fixture-format.ts` reads `CANONICAL_MUTATION_ORIGINS`. Removing a frozen id breaks the freeze contract and can break saved fixtures. Keep the id. Add a comment that marks it reserved and says that nothing emits it.

Alternative: delete it. Rejected for the reasons above. The cost of keeping it is one string.

### D6. Remove the automation members from the surface and history groups

`automationFrames` in `editor-history-groups.ts` serves only the deleted adapters. Remove it. `editor-history-group-registry.ts` and `editor-compare-engine-registry.ts` have no other users, so delete them. Keep `HistoryGroup` itself, because interactive commands use it.

Keep `automationWriteRefusal` in `paginated-surface-contract.ts` and the surface. Replace-all (`docx-editor-replace-all.ts`) asks it for each match, so one refused match does not refuse its neighbors. Interactive code also writes through `applyAutomationOps`. Task 6.3 decides whether these names change.

### D7. Withdraw agent requirements in other in-flight changes by note, not by rewrite

Other changes under `openspec/changes/` have agent scenarios (for example, `peer-to-peer-yjs-collaboration-demo/specs/headless-collaboration-client/spec.md`). This change does not rewrite them. It adds a short note at the top of each affected file that says the agent requirements are withdrawn by `remove-automation-lane`. Their owners remove the requirements when they next change those files.

## Risks / Trade-offs

- [The diagnostics move breaks a lane boundary] → Run `bun run build:packages` and `bun run lint` after the move, and update the DAG table in the same task.
- [A deleted export has a hidden user] → Before deletion, search `packages` and `examples` for each export name. The earlier search found none.
- [`paginated-surface.ts` shrinks below its line cap by more than 150 lines] → `scripts/check-max-lines-caps.mjs` fails. Lower the per-file cap in `.oxlintrc.json` in the same task.
- [Diagnostic codes become dead] → Remove a code only after a search shows that no editor path emits it. Update `docs/guides/diagnostics.mdx` at the same time.
- [Consumers of the published `core` package lose an API] → Add a breaking entry to `packages/core/CHANGELOG.md`. Release it in the next major version.

## Migration Plan

Consumers that import `@docx-editor.dev/core/automation` or the browser automation exports have no replacement. They must stay on the last version that ships the lane. Rollback is a revert of the change commits.
