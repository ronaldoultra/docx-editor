# @docx-editor.dev/core

## Unreleased

### Major Changes

- Remove the `automation` lane. The editor supports interactive editing only, so the package no longer has an API for AI editing, agent editing, or script-driven document automation. These exports have no replacement. If you use them, stay on version 2.39.0.
  - Remove the `@docx-editor.dev/core/automation` subpath.
  - Remove these exports from `@docx-editor.dev/core/editor`: `createBrowserAutomationHost`, `BROWSER_AUTOMATION_CAPABILITIES`, `BrowserAutomationHost`, `HistoryGroupRun`, `AutomationEndpoint`, `AutomationHandle`, `AutomationHandleRef`, `AutomationObjectKind`, `AutomationSpan`, `beginEditorPreview`, `editorPreviewActive`, `EditorPreviewFork`, `EditorPreviewRefusal`, `reportAutomationException`, `reportAutomationRefusal`, and `reportAutomationReviewSkip`.
  - Rename `PaginatedSurface.applyAutomationOps` to `applyCommandOps`. The replace commands still use it, so only the name changes.
  - Remove the `role` field from `CollaborationIdentity`. Its `'agent'` value is gone, and no code reads the `'human'` value.
  - Remove `'automation'` from `EditRejectionOrigin` and `FailureStage`. Remove the `automationEdits` counter from `SessionActivity`.
  - Remove the diagnostic codes that only automation or the preview emitted: `edit.comment-author-mismatch`, `edit.comment-author-required`, `edit.field-result-unsupported`, `edit.field-unsupported`, `edit.no-styles-defined`, `edit.preview-active`, `edit.preview-composing`, `edit.preview-diverged`, `edit.preview-unsupported`, `edit.read-after-commit`, `edit.style-not-defined`, `edit.tracked-deleted-text-only`, `edit.tracked-operation-unsupported`, `edit.tracked-own-pending-change`, `edit.tracking-author-required`, `edit.tracking-mode-unsupported`, and `edit.tracking-unsupported-host`.
  - Remove the `editor.previewContent` translation key.
