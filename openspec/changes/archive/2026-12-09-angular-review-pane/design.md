# Design

## Context

See `proposal.md` for the motivation. The current state that shapes the approach:

- The engine owns all review state and writes. `Editor.getReviewItems()` returns `ReviewItemPlacement` values with `key`, `author`, `initials`, `date`, `text`, `replyIds`, `readOnly`, `activatable`, `anchorY`, `pageIndex`, and `isActive`. A revision counter changes exactly when that list changes.
- The engine enables `review.addComment` only while some chrome is registered through `setCommentDraftChrome`. `DocxReviewRail` (`packages/angular/src/lib/review/review-rail.ts`) already bridges `registerCommentDraft` to that call. The Add comment controls render only while `ReviewRailContext().mounted > 0`.
- The viewport already reserves the review gutter while a column claims it (`review-gutter.ts`, `review-gutter-live.ts`). The full column is `REVIEW_PANE_GUTTER` (316 px) at the inline end.
- The store exports `collectReviewItems(input: ReviewModelInput)` and `revisionItemsOf(part)`. Their shapes match `CollectReviewItems` and `revisionItemsOfParagraph` in `ReviewModuleContribution` after one filter by paragraph id.
- The `editor` lane already imports from `store`, so the module factory adds no new lane edge.
- The removed Vue adapter never had a card column. That column came from a separate package. This change builds it new and reuses only the Angular rail, gutter, and draft-request pieces.
- Lint caps files at 1000 lines. Chrome styles live in `packages/core/src/styles/editor.css`, with `--doc-*` tokens only.

## Goals / Non-Goals

**Goals:**

- Hide every comment control that cannot work now, and restore them in one last task.
- Ship a working queue (`createReviewModule()`) and a pane that reads, writes, and decides comments and tracked changes.
- Keep each piece composable: a host can mount `<docx-editor-review-pane>` inside its own `docxEditorRoot`.

**Non-Goals:**

- Custom review items (`ReviewCustomItem`) beyond plain text cards.
- Comment mentions, rich text in comments, and comment attachments.
- Review pane layout for print. Print keeps its current comment handling.
- Collaboration presence on cards.

## Decisions

### 1. Hide by registration, not by flags

The Add comment controls already render only while a review column is registered. So the pane stays out of the packaged editor until the last task, and nothing else needs a flag. The only control that shows without a column is the `review.comments` toggle, so it leaves the default bar (`defaultToolbar: false` in `review-chrome-controls.ts`). The last task sets it back.

The Review menu rows Revision markup options, Previous change, Next change, Accept all, Reject all, and Compare documents, the Markup options submenu with its Reviewers row, and the Suggesting item of the editing mode menu, also leave until the last task. The menu rows leave `CHROME_MENUS`, so every adapter drops them. Markup options is an Angular addition to the Review menu, so it leaves the template of `menu.component.ts`. Suggesting leaves only the Angular menu (`MENU_OPTIONS`): the engine command and the host `mode` input keep working, and the trigger still shows the mode when a host or the document enters it. The two specs that exercise the Suggesting item are skipped, not deleted, so that the last task restores them.

Alternative: a temporary `experimental` input on `<docx-editor>`. Rejected, because it adds public API that the change removes again.

### 2. The review module factory lives in `core/editor`

`createReviewModule(options?)` in `packages/core/src/editor/review-module.ts` returns an `EditorModule` with `id: 'review'`. It wraps `collectReviewItems` and builds `revisionItemsOfParagraph` from `revisionItemsOf` filtered by paragraph. `options.displayModes` narrows the default list `['all-markup', 'simple-markup', 'proposed', 'original']`.

Alternatives:

- Keep the module in the example only. Rejected, because every host would copy the same derivation.
- Put it in the Angular package. Rejected, because the module is framework-neutral.

A comment in `packages/core/src/layout/index.ts` says the derivation belongs to a separate review module and stays out of `layout`. The factory respects that: `layout` still does not export the derivation, and the module is opt-in through `modules`.

### 3. One pane component with internal card parts

- `<docx-editor-review-pane>` (public) registers with `ReviewRailContext` on mount, reads the items through `injectEditorState` keyed on the review revision counter, and reads `snapshot.reviewPaneOpen`.
- Internal parts: `review-card-comment`, `review-card-revision`, `review-card-draft`, and a shared `review-composer` (text area with Save and Cancel). Each part stays well under the line cap.
- Text binds through Angular interpolation only. No `innerHTML`.

### 4. Card placement is a pure function

`layoutReviewCards(items, heights, gap)` returns a top for each card: start at `anchorY` on its page, push down past the previous card, and keep document order. Items with `anchorY === null` follow the previous card. A `ResizeObserver` reports card heights. The function is pure, so a spec can test it without DOM.

Alternative: CSS flow without anchors. Rejected, because cards would drift from their lines on long pages.

### 5. The draft pins the selection

On a draft request, the pane calls `getSelectionPlacement()` for the anchor and `retainSelection()` for the pin. It opens a draft card at that anchor and focuses its text area. Save calls `addComment(text)`. Cancel, Escape, and a destroyed pane call `releaseSelection(pin)`. A refused save keeps the draft open and shows the localized reason.

### 6. Active item sync goes through the engine

A click on a card calls `setActiveReviewItem(key)`. The pane follows `isActive` on the placements, so the caret direction needs no separate listener. The active card scrolls into view inside the pane only.

### 7. Packaged mount gate

`<docx-editor>` mounts the pane in `docx-editor-side-panes.component.ts` when the engine reports a review module and `reviewPane()` is not `false`. The pane shares the inline-end side with the keywords pane: the keywords pane opens outside the review gutter.

## Risks / Trade-offs

- [Large documents have many items, and cards cost layout time] → Render only cards whose tops fall inside the scroll viewport plus one screen. Keep the placement function linear.
- [`anchorY` comes from layout and can lag one frame after an edit] → Recompute placement on the review revision counter and on layout change, not on every keystroke.
- [The `review.comments` default change is public behavior] → It is temporary. The last task restores it, and a spec covers both states.
- [Text from the file is untrusted] → Interpolation only, plus a spec with markup in a comment.
- [The keywords pane and the review pane compete for the inline end] → A spec covers both panes open at once.

## Migration Plan

1. Hide the toggle (done before implementation starts).
2. Ship `createReviewModule()` and switch the example to it.
3. Build the pane in the composed example first, behind `docxEditorRoot`, while the packaged editor still mounts nothing.
4. Mount the pane in `<docx-editor>` and restore the toggle in one task.

Rollback: remove the mount from `<docx-editor>` and set `defaultToolbar: false` again. The composable pane and the module can stay.
