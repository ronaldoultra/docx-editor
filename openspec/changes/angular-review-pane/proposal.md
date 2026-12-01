# Proposal

## Why

The Angular adapter shows review controls that do nothing. The Comments toolbar button toggles `reviewPaneOpen`, but no component paints a review pane. Add comment never appears, because no review column registers with `ReviewRailContext`. In suggesting mode, the engine records tracked changes, but the example review module returns an empty queue (`collectReviewItems: () => []`). So the user cannot see, accept, reject, or navigate the changes.

The engine already has the full review API: `getReviewItems`, `addComment`, `replyToReviewItem`, `setCommentText`, `setCommentResolved`, `deleteReviewItem`, `acceptReviewItem`, `rejectReviewItem`, and `setActiveReviewItem`. The i18n catalogs already hold the `comments.*` and `review.*` strings. The missing parts are a real review module and the Angular review pane.

## What Changes

- **Hide the comment chrome until this change is complete.** The `review.comments` control leaves the default toolbar (`defaultToolbar: false`). The Add comment controls of the toolbar and the context menu already render nothing while no review column is registered. The Review menu drops Revision markup options, Previous change, Next change, Accept all, Reject all, Compare documents, and Markup options, and the editing mode menu drops Suggesting, because the user cannot see or decide the changes without the pane. The packaged `<docx-editor>` mounts no review pane until the last task. The last task restores all of these controls.
- Add a public review module factory, `createReviewModule()`, to `@docx-editor.dev/core/editor`. It wires the store derivation (`collectReviewItems`, `revisionItemsOf`) into `ReviewModuleContribution`, so that the review queue is not empty.
- Add the public component `<docx-editor-review-pane>` to `@docx-editor.dev/angular`. It registers with `ReviewRailContext`, reserves the review gutter, and paints one card for each item of `editor.getReviewItems()` beside its anchor line. It follows `snapshot.reviewPaneOpen`.
- Add the comment draft to the pane: Add comment pins the selection, opens a draft card, and saves it with `editor.addComment`. Cancel releases the pin.
- Add comment card actions: reply, edit, resolve, reopen, and delete.
- Add revision card actions: accept, reject, and reply. The card says what the revision did: inserted, deleted, moved, or a formatting change.
- Keep the active item in step between the pages and the pane: a click on a card activates its range, and a caret in a commented or revised range activates its card.
- Mount the pane in the packaged `<docx-editor>` when the engine has a review module. Add the `reviewPane` input (`boolean`, default `true`) so that a host can turn it off.
- Update the example to use `createReviewModule()` and to cover the full review flow in e2e tests.

## Capabilities

### New Capabilities

- `angular-review-pane`: The review pane of the Angular adapter: comment and revision cards, the comment draft, card actions, active-item sync with the pages, and the rule that hides comment chrome while no pane is mounted.
- `core-review-module`: The public review module factory of the core engine, which supplies the review queue derivation to `createDocxEditor`.

### Modified Capabilities

- `angular-adapter-chrome`: The "Review chrome" requirement adds the review pane and the Add comment control to the review chrome that the adapter provides.

## Impact

- **Core**: `packages/core/src/editor/review-chrome-controls.ts` (`comments` leaves the default bar, then returns), a new `packages/core/src/editor/review-module.ts`, its export in the `editor` entry, and review pane classes and `--doc-*` tokens in `packages/core/src/styles/editor.css`. The `editor` lane takes a dependency on the `store` review reads; record the edge in `docs/architecture/production-engine-packages.md` if it is new.
- **Angular**: new files under `packages/angular/src/lib/review/` (pane, cards, draft, composer), `docx-editor.component.ts` or `docx-editor-side-panes.component.ts` (mount and `reviewPane` input), `public-api.ts`, `README.md`, and the API snapshot `docs/api/docx-editor-angular/index.api.md`.
- **i18n**: reuse `comments.*` and `review.*`. Add any new key to both `en.json` and `pt-BR.json`.
- **Example**: `examples/angular/src/app/review-module.ts` (removed or replaced by `createReviewModule()`), `app.component.ts`, `composed/composed-editor.component.ts`, and a new `examples/angular/e2e/review.e2e.ts`.
- **Security**: comment text, author names, and initials come from the file. The pane renders them only as text.
- **Dependencies**: none.
