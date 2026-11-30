# Design

## Context

See `proposal.md` for the motivation. The keyword logic is already in the library (`packages/angular/src/lib/keywords/`: `findDocxKeywords`, `replaceDocxKeywords`, `replaceDocxKeywordMatch`, `insertDocxKeyword`, `injectDocxKeywords`). Only the UI and its button are in the example (`examples/angular/src/app/keywords/keywords-panel.component.ts`).

The rulers commit (`ba66dd3f`) set a pattern for a chrome control whose UI the adapter paints. The slot `review.rulers` maps to the view command `toggleRulers`. `createEditorViews` in `docx-editor-view-commands.ts` holds the flag, and `snapshot().showRulers` exposes it. `DocxEditorComponent.showRulers` reads the snapshot.

Constraints:

- `packages/angular/src/lib/docx-editor.component.ts` has 964 lines. Its lint cap is 1000.
- `packages/core/src/editor/chrome-controls.ts` has 1070 lines and a per-file cap in `.oxlintrc.json`. The new slot adds about 2 lines there.
- Library strings come from `packages/core/src/i18n/`. Chrome CSS uses `--doc-*` tokens.
- The Angular component runs the engine outside the Angular zone, and it must work without zone.js.

## Goals / Non-Goals

**Goals:**

- One engine command opens and closes the pane from the menu, the toolbar, the pane close button, and the host.
- The pane works with no host data, and it uses host keys and values when they exist.
- The same pane component serves the packaged and composed layouts.

**Non-Goals:**

- A Vue or React keywords pane. Only the engine slot is shared now.
- Fetching values in the adapter. The host loads values (for example from a service record) and passes them in.
- Persisting values in the document or in browser storage.
- Changes to the keyword scan and replace functions.

## Decisions

### Engine holds the open state, the adapter paints the pane

Add the view command `toggleKeywordsPane` next to `toggleRulers` in `createEditorViews`, and the snapshot field `showKeywordsPane`. Add the slot `insert.keywords` to the Insert group in `insert-chrome-controls.ts` with `defaultToolbar: true`, `state: { kind: 'command' }`, and the Material Symbol `data_object` icon in `generated-icon-paths.ts`. Map it in `toolbar-commands.ts`, and place it in `CHROME_MENUS` after `insert.watermark`.

`toolbarCommandState` then gives the enabled state and the active state, and the menu bar and toolbar render the slot with no Angular code. When the root has no document, the view gate returns the usual "no document" reason. To disable the slot for `keywords: false`, a mounted pane registers with the engine through a new facade setter, `setKeywordsPaneChrome(): () => void`. It follows the `setBookmarkChrome` and `setCommentDraftChrome` setters of `createEditorPopupChrome`: the call registers and the returned function disposes. The view command refuses with `unavailable` and a translated reason while no pane is registered, and disposing the last registration also clears `showKeywordsPane`.

Alternative: an Angular-only signal and a host-row in the Insert menu. Rejected: the toolbar would need a shaped part, a composed host would need its own button, and the enabled state would get a second source, which `AGENTS.md` forbids.

### Controlled open state follows the `textBlocks` model

`DocxEditorKeywordsOptions` has `open`, `defaultOpen`, and `onOpenChange`, like `DocxEditorTextBlocksOptions`. Rules:

- Uncontrolled: the engine flag is the state. `defaultOpen: true` runs `toggleKeywordsPane` once after the first load.
- Controlled (`open` defined): the pane renders from `open`. The adapter syncs the engine flag to `open` with an effect, so the toolbar active state agrees. A toggle request calls `onOpenChange(!open)` and then puts the flag back to `open` until the host changes it.
- `onOpenChange` fires on every request in both modes.

### Values: host map plus a user draft

The pane keeps a `linkedSignal` draft over the host `values` input. A new `values` object resets only the fields that the user did not edit since the last input. This matches "the service record changed, but keep what the user typed". Each edit calls `onValuesChange` with the full draft map. `values` accepts `Record<string, string>` or `ReadonlyMap<string, string>` (`DocxKeywordValues`). Reads use `Map` or `Object.hasOwn`, so `__proto__` and `constructor` keys are plain keys.

### Rows are the union of document keys and host keys

Rows come from `injectDocxKeywords` matches, grouped by key, plus each host `keys` entry. Order: host keys in host order, then document-only keys in document order. A host key with no match shows "not found" and has no go-to action. Labels and descriptions render with text interpolation only.

### Side panes move into one internal component

Move the navigation, text blocks, and keywords pane blocks of the `docx-editor.component.ts` template into an internal `docx-editor-side-panes.component.ts` (exported `@internal`, per the `NG3004` note). It takes the resolved options as inputs and forwards the pane outputs. This makes room for the `keywords` input and keeps the file under its cap. The behavior of the navigation and text blocks panes does not change, and their specs must pass unchanged.

### Pane component shape

`<docx-editor-keywords>` is public and standalone. It registers with `setKeywordsPaneChrome` for as long as it exists, and renders its panel only while it is open. So `<docx-editor>` keeps the element mounted whenever `keywords` is not `false`, and a composed host enables the slot by placing the element. It reads the context with `injectDocxEditorContext()`, so it works inside `<docx-editor>` and inside a composed `docxEditorRoot`. It uses `injectDocxKeywords` with `highlight` bound to its switch, so `injectHighlights` removes the marks on destroy. It docks at `side` (default `'end'`) with `paneWidth` (default `300`), and reuses the shared side pane styles from `text-blocks.styles.ts` and `editor.css`. Insert and go-to buttons call `guardToolbarMousedown`, so the caret keeps its place. Editable state comes from `snapshot().editable`, and the disabled reason comes from the engine translation for viewing mode.

## Risks / Trade-offs

- [`insert.keywords` is a public `ChromeSlotId`] → Choose the name once and document it. A rename later is breaking.
- [A new default toolbar icon changes the toolbar of every adapter] → The Vue and React adapters render the slot from the registry. Without a pane registration the slot is disabled with a reason, not broken. Their toolbar snapshot tests may need an update.
- [Controlled open state can disagree with the engine flag for one frame] → The sync effect runs before the next render, and the specs check the active state after `settle`.
- [Large documents rescan on each change] → `injectDocxKeywords` already scans linearly on committed changes only. The pane does not scan while it is closed.
- [Moving the side panes can break the existing pane specs] → Do the move as its own task, and run the navigation and text blocks specs before the keywords work starts.

## Migration Plan

The example drops its own button and panel in the same change. Hosts that copied the example panel can delete it and pass `keywords` with their keys and values. Rollback: revert the change. The keyword functions stay unchanged.
