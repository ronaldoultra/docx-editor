# Proposal

## Why

This fork is an interactive editor only. It will not support AI editing, agent editing, or script-driven document automation. The `automation` lane in `@docx-editor.dev/core` exists only to serve those uses: upstream, the removed `@docx-editor.dev/editor-api` package programs against it. The lane is about 21,700 lines in 97 files. No package or example in this repository uses it. It adds a public API surface, a second write entry point, and an "agent" identity that the project will not support.

## What Changes

- **BREAKING** Remove the `@docx-editor.dev/core/automation` subpath and the `packages/core/src/automation/` lane.
- **BREAKING** Remove the browser automation exports from `@docx-editor.dev/core/editor`: `createBrowserAutomationHost`, `BROWSER_AUTOMATION_CAPABILITIES`, `BrowserAutomationHost`, `HistoryGroupRun`, the `Automation*` handle and span types, `beginEditorPreview`, `editorPreviewActive`, `EditorPreviewFork`, `EditorPreviewRefusal`, `reportAutomationException`, `reportAutomationRefusal`, and `reportAutomationReviewSkip`.
- **BREAKING** Remove the `'agent'` value of the collaboration identity `role`.
- **BREAKING** Remove `'automation'` from the edit rejection origin and the session edit origin. Remove the `automationEdits` session counter.
- Move the diagnostic vocabulary, diagnostic hints, diagnostic mapping, and `revisionDateNow` out of the lane. The interactive editor still uses them. Their behavior does not change.
- Keep the frozen origin id `mutationAgent` as a reserved id. Nothing emits it after this change.
- Mark AI editing, the editor API, plugins, and MCP as out of scope in the active production authority. Mark the agent requirements of other in-flight changes as withdrawn.

## Capabilities

### New Capabilities

- `core-editing-entry-points`: The ways a document edit can enter the engine. Edits come only from the interactive editor, its commands, undo and redo, and collaboration replicas. The packages expose no programmatic automation API and no AI integration.

### Modified Capabilities

None. No main spec under `openspec/specs/` describes the automation lane.

## Impact

- **Code**: `packages/core/src/automation/` (deleted). In `packages/core/src/editor/`: `automation-host.ts`, `editor-preview.ts`, `editor-preview-port.ts`, and `editor-automation-registry.ts` (deleted); `docx-editor.ts`, `index.ts`, `editor-diagnostics.ts`, `diagnostic-codes.ts`, `document-open-failure.ts`, `editor-performance.ts`, `editor-session.ts`, `docx-editor-review-writes.ts`, `editor-history-groups.ts`, `editor-history-group-registry.ts`, `paginated-surface.ts`, and `paginated-surface-contract.ts` (changed). Also `contracts/diagnostics.ts` and `collaboration/index.ts`.
- **Build**: `packages/core/package.json` `exports`, `packages/core/tsup.config.ts`, and `packages/core/tsconfig.json`.
- **Public API**: the `core` API snapshots change. This is a breaking change and needs a `CHANGELOG.md` entry.
- **Adapters**: none. `packages/angular` and `examples/angular` do not use the lane.
- **Docs and specs**: `docs/architecture/production-engine-packages.md`, `docs/guides/diagnostics.mdx`, `AGENTS.md`, and `openspec/changes/typed-ooxml-paragraph-editor/` (`deferred-features.md`, `design.md`, `baseline.md`). Agent requirements in `peer-to-peer-yjs-collaboration-demo`, `typed-revisions-and-comments`, `typed-content-controls`, `sub-frame-large-document-typing`, and `full-document-yjs-collaboration`.
