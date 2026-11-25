# Tasks

## 1. Test harness and parity ledger

- [x] 1.1 Add the Angular unit-test builder (`@angular/build:unit-test`, runner `vitest`) with an `angular.json` in `packages/angular`, and a root `test:angular` script; verify a trivial `docx-editor.component.spec.ts` that mounts `<docx-editor>` with a fixture document passes under `bun run test:angular`
- [x] 1.2 If task 1.1 cannot run engine layout under the builder, switch to `@analogjs/vitest-angular` with the same spec file, record the reason in `design.md` D5, and verify the same spec passes (not needed: task 1.1 runs engine layout under the builder; see D5)
- [x] 1.3 Make `scripts/test/run-parallel.mjs` and `scripts/test/changed.mjs` skip `packages/angular`, and print a `test:angular` reminder from `test:changed` when `packages/angular` or `packages/core/src/editor` changed; verify with `bun run test:changed --list` and a script test in `scripts/__tests__/`
- [x] 1.4 Add a spec that asserts the Angular tests load one copy of `@docx-editor.dev/core`, and verify it fails when a second copy is aliased in
- [x] 1.5 Write `parity-ledger.md` with one row per non-deprecated `@docx-editor.dev/vue` export and per `packages/vue/test` file, every row `todo`; verify the row count matches the API snapshot and the test directory
- [x] 1.6 Add `scripts/check-angular-parity.mjs` and a `check:angular-parity` script that fail on a missing ledger row or on an Angular export without a TSDoc release tag; verify with a script test that covers a missing row and a `dropped` row without a reason
- [x] 1.7 Add `bun run test:angular` and `bun run check:angular-parity` to the Verify list in `AGENTS.md`, and verify the commands run as written

## 2. Base layer

- [x] 2.1 Add `DocxEditorContext` and the `docxEditorRoot` directive that create one engine, provide it, and destroy it; verify specs for two independent roots and for release on destroy
- [x] 2.2 Add the viewport and content components with attach and detach; verify a spec that detach keeps undo history and selection, and a spec that the scroller has `docx-editor__scroll-container` and `role="region"`
- [x] 2.3 Add the single engine subscription and `injectEditorState(selector, isEqual)` (D2); verify specs that an unrelated change does not notify, that a page-count read sees the post-layout count, and that one listener serves many consumers
- [x] 2.4 Add `injectEditorCommand`, `injectEditorValueCommand`, and `injectEditorEvent` over `toolbarCommandState` and `runToolbarCommand`; port the claims of `use-editor-command.test.ts` and verify the specs pass
- [x] 2.5 Add `provideDocxEditorI18n`, `injectTranslation`, chrome direction, and the `locale` setter; port the claims of `toolbar-direction.test.ts`, `form-field-i18n.test.ts`, and `paragraph-style-labels.test.ts`, and verify the specs pass (the toolbar and packaged-editor claims of these files move to tasks 3.1, 4.2, and 4.5)
- [x] 2.6 Add color mode and scope class handling; port the claims of `root-color-mode.test.ts` and `scope-dispose.test.ts`, and verify the specs pass
- [x] 2.7 Add zone handling for zone.js and zoneless apps; verify one spec with zone.js and one zoneless spec that controls update after a committed change
- [x] 2.8 Add host-window resolution through `editor/host-realm.ts` helpers; port the `DocxEditorWindow` claims of `host-window-chrome.test.ts` and verify the spec passes (the picker claim moves to task 4.2)
- [x] 2.9 Document the composition API in `packages/angular/README.md` with a root-viewport-content example, update the ledger rows, and verify `bun run check:angular-parity` and `bun run api:check` pass

## 3. Packaged component

- [x] 3.1 Rebuild `<docx-editor>` on the base layer (D4) with `document`, `mode` including `suggesting`, `locale`, `i18n`, `colorMode`, `zoom`, `zoomMode`, `author`, `fieldResults`, `contentLockPolicy`, and `lockedControlNavigation`; port the claims of `live-props.test.ts`, `field-results-prop.test.ts`, `content-lock-policy-prop.test.ts`, `locked-control-navigation-prop.test.ts`, and `editing-mode-author.test.ts`, and the packaged-editor claims of `form-field-i18n.test.ts` and `toolbar-direction.test.ts`
- [x] 3.2 Add construction-time inputs `modules`, `fonts`, `fontShaping`, and `imageDecodePort` that recreate the engine; port the claims of `fonts-prop.test.ts`, `font-origins.test.ts`, `font-shaping-lifecycle.test.ts`, and `image-decode-port-prop.test.ts`
- [x] 3.3 Add outputs `change`, `selectionChange`, `openFailure`, `error`, and methods `load`, `save`, `focus`, `exec`, `snapshot`, `getEditor`; port the claims of `lifecycle-regression.test.ts`, `sugar-host.test.ts`, and `paginated-form-save.test.ts`
- [x] 3.4 Update `examples/angular` to use the new inputs, extend `examples/angular/e2e/editor.e2e.ts` for live zoom and save, and verify `bun run test:e2e:angular` passes
- [x] 3.5 Re-extract the API snapshot, update the ledger and README, and verify `bun run api:check` and `bun run check:angular-parity` pass

## 4. Toolbar

- [x] 4.1 Add the toolbar compound with registry-driven groups and `docxSlot` overrides (D3); port the claims of `chrome-composition.test.ts` and `toolbar-host-groups.test.ts`
- [x] 4.2 Add history, text formatting, font family and size, and paragraph style controls; port the claims of `toolbar-picker-accessibility.test.ts` and `toolbar-dev-warnings.test.ts`, the claim of `paragraph-style-labels.test.ts`, and the picker claim of `host-window-chrome.test.ts`
- [x] 4.3 Add the color picker, highlight, alignment, lists, indent, and line spacing controls, and verify specs for each control's enabled state and value
- [x] 4.4 Add table, table border, and table cell fill controls; verify specs that cover border target labels and disabled reasons outside a table
- [x] 4.5 Add link and direction controls; port the claims of `toolbar-link-platform.test.ts`, and the direction button claims of `toolbar-direction.test.ts`
- [x] 4.6 Show the toolbar in `<docx-editor>` with the `chrome` input (`false` hides it), extend the browser test to bold a word from the toolbar, and verify `bun run test:e2e:angular` passes
- [x] 4.7 Document toolbar composition and overrides in the README, update the ledger and API snapshot, and verify `bun run api:check` and `bun run check:angular-parity` pass

## 5. Menu bar, context menu, and keyboard

- [x] 5.1 Add the menu bar compound from `CHROME_MENUS`; port the claims of `menu-composition.test.ts`, `menu-opening.test.ts`, and `menu-download-name.test.ts`
- [x] 5.2 Add the context menu compound with clipboard, table, and TOC items; port the claims of `context-menu.test.ts`, `context-menu-target.test.ts`, `context-menu-start.test.ts`, `context-menu-placement.test.ts`, `context-menu-link.test.ts`, and `context-menu-chart.test.ts`
- [x] 5.3 Add keyboard navigation and dismissal for menus and popups; port the claims of `context-menu-keyboard.test.ts` and `chrome-popup-dismissal.test.ts`
- [x] 5.4 Add the `menu` and `contextMenu` inputs to `<docx-editor>`, extend the browser test to open the context menu on a table cell, and verify `bun run test:e2e:angular` passes
- [x] 5.5 Update the README, ledger, and API snapshot, and verify `bun run api:check` and `bun run check:angular-parity` pass

## 6. Popups and dialogs

- [x] 6.1 Add the `DOCX_EDITOR_POPUPS` token, the popup renderer, and dialog parts; port the claims of `popup-config.test.ts`, `engine-popup-renderers.test.ts`, and `dialog-customization.test.ts`
- [x] 6.2 Add the hyperlink popup; port the claims of `hyperlink-as-child.test.ts` and `link-row-chrome.test.ts`, and the `javascript:` URL claim of `security.test.ts`
- [x] 6.3 Add the page setup, paragraph, and watermark dialogs; port the claims of `paragraph-dialog.test.ts`, `paragraph-hooks-lock-state.test.ts`, and `watermark-dialog.test.ts`
- [x] 6.4 Add the bookmark, split cell, text form field, and invalid text form field dialogs; port the claims of `bookmark-dialog.test.ts`
- [x] 6.5 Add the export and print dialogs; port the claims of `export-popup.test.ts` and `print-popup.test.ts`
- [x] 6.6 Add the equation popup; port the claims of `equation-popup.test.ts`
- [x] 6.7 Add the `popups` and `hyperlinkPopup` inputs to `<docx-editor>`, update the README, ledger, and API snapshot, and verify `bun run api:check` and `bun run check:angular-parity` pass

## 7. Navigation

- [x] 7.1 Add the navigation pane compound with find, go to, and headings tabs, and the find shortcut; port the claims of `navigation-pane-host.test.ts`, `navigation-goto.test.ts`, and `navigation-heading-page-break.test.ts`
- [x] 7.2 Add search, outline, and go-to state helpers and the document outline; port the claims of `text-highlights.test.ts` and `highlights-background-layout.test.ts`
- [x] 7.3 Add the `navigation` input to `<docx-editor>`, extend the browser test to find a word with Ctrl+F, and verify `bun run test:e2e:angular` passes
- [x] 7.4 Update the README, ledger, and API snapshot, and verify `bun run api:check` and `bun run check:angular-parity` pass

## 8. Images, objects, shapes, and charts

- [x] 8.1 Add image insert, wrap, alt text, and properties controls; port the claims of `image-authoring.test.ts`, `image-insert-refusal.test.ts`, `image-overlay-history.test.ts`, and `image-panel-rows.test.ts`
- [x] 8.2 Add object controls and the side panel; port the claims of the object control types in `object-control-types.ts` as compile-time specs (the side panel needs its packaged panes, so the Chart pane, the Format shape pane, `injectSelectedChart`, and `injectSelectedShape` also landed here)
- [x] 8.3 Add the chart insert (the shape pane and the chart pane landed with 8.2); verify specs that a chart type change and a shape fill change commit through the engine
- [x] 8.4 Update the README, ledger, and API snapshot, and verify `bun run api:check` and `bun run check:angular-parity` pass

## 9. Header, footer, notes, content controls, and page furniture

- [x] 9.1 Add header and footer chrome; port the claims of `header-footer-chrome.test.ts`
- [x] 9.2 Add notes chrome, note preview, note properties dialog, and the notes context menu; port the claims of `notes-context-menu.test.ts`
- [x] 9.3 Add the content control compound and widget; port the claims of `content-control-widget-parts.test.ts`
- [x] 9.4a Add the page number; port the claims of `page-number.test.ts` and `page-number-opening.test.ts`
- [x] 9.4b Add the ruler frame (`DocxEditorRulers`), the vertical ruler, and the ruler ticks (`generateRulerTicks`, `RulerTick`, `RulerUnit`); port the ruler claims of `viewport-rail.test.ts`, `editor-accessibility.test.ts`, and the vertical ruler claim of `props-primitives.test.ts`
- [x] 9.4c Add the horizontal ruler with the drag of indents, tab stops, and margins; port the horizontal ruler claim of `props-primitives.test.ts`
- [x] 9.5a Add the loading parts (`DocxEditorLoading`, `DocxEditorLoadingSpinner`) and the font notice (`DocxEditorFontNotice`); port the claims of `loading-indicator.test.ts` and `loading-continued.test.ts`, and the loading and font notice claims of `chrome-composition.test.ts`
- [x] 9.5b Add the open-failure part (`DocxEditorOpenFailure`); port the claims of `open-failure-part.test.ts`
- [x] 9.5c Add the unsupported-element registry and parts (`UnsupportedElements`, `UnsupportedElementPlaceholder`, `DocxEditorUnsupportedElement`); port the claims of `unsupported-elements.test.ts`
- [x] 9.6 Add the `rulers` and `openFailure` inputs to `<docx-editor>`, update the README, ledger, and API snapshot, and verify `bun run api:check` and `bun run check:angular-parity` pass

## 10. Review

- [x] 10.1a Add the review author styles (`DocxEditorAuthorStyle`, `DocxEditorColorByChangeType`, the revision style registry, `injectReviewAuthors`); port the reviewer-icon claim of `chrome-composition.test.ts`
- [x] 10.1b Add the review gutter geometry (`reviewGutter`, `ReviewGutter`, `ReviewGutterInput`); port the claims of `review-gutter.test.ts`
- [x] 10.1c Add the review rail registry (`ReviewRailRegistry`, `ReviewRailContext`, `injectReviewGutter`), the viewport reservation, the navigation shift, and the ruler narrowing; port the review rail claims of `viewport-rail.test.ts`
- [x] 10.1d Add the comment draft request (`injectCommentDraftRequest`) and the Add comment context menu row; port the claims of `use-comment-draft-request.test.ts` and the Add comment claims of `context-menu.test.ts` and `toolbar-host-groups.test.ts`
- [x] 10.2 Add revision markup display and its dialog; port the claims of `revision-markup.test.ts` and `review-overflow-navigation.test.ts`
- [x] 10.3 Add the compare documents dialog and document refresh; port the claims of `document-refresh-edit.test.ts`
- [x] 10.4 Add the `revisionMarkup` and `reviewDisplayMode` inputs to `<docx-editor>`, extend the browser test to type in suggesting mode, and verify `bun run test:e2e:angular` passes
- [x] 10.5 Port the remaining claims of `editor-accessibility.test.ts`, `editor-composition.test.ts`, `runtime-audit.test.ts`, `selection-range-state.test.ts`, `scoped-chrome-anchor.test.ts`, `slot-ref.test.ts`, `props-primitives.test.ts`, `merge-arrangement.test.ts`, `deferred-notifier.test.ts`, and `hydration-renderer-slots.test.ts`, or mark them `dropped` with a reason
- [x] 10.6 Verify the ledger has no `todo` row with `bun run check:angular-parity`

## 11. Remove the Vue adapter

- [x] 11.1 Move the oxlint fixtures in `scripts/__tests__/oxlint-rules.test.ts` from `packages/vue` paths to `packages/angular` paths and remove the Vue overrides from `.oxlintrc.json`; verify `bun test scripts/__tests__/oxlint-rules.test.ts` and `bun run lint` pass
- [x] 11.2 Remove the Vue entries from `scripts/lib/packages.mjs`, `scripts/api-forgotten-exports.baseline.json`, `scripts/__tests__/build-core-declarations.test.ts`, `scripts/__tests__/build-declarations.test.ts`, `packages/core/src/store/__tests__/adapter-authority.test.ts` (add the Angular package), and `packages/core/src/styles/__tests__/stylesheet-parses.test.ts`; verify those tests pass
- [x] 11.3 Remove the Vue JSX settings and preload from `bunfig.toml`, and the Vue build from `build:packages` in `package.json`; verify `bun run build:packages` and `bun run test` pass
- [x] 11.4 Delete `packages/vue`, `docs/api/docx-editor-vue/`, and the superseded changes `vue-composable-adapter-parity` and `vue-drawing-authoring-parity`, then run `bun install`; verify `vue` leaves `bun.lock`
- [x] 11.5 Update `README.md`, `AGENTS.md`, and `packages/i18n/package.json` text that names the Vue adapter, and drop the Vue rows and the check from the ledger and `check-angular-parity.mjs`; verify the repository scan in `angular-adapter-packaging` finds no match
- [x] 11.6 Run the full Verify list (`typecheck`, `lint`, `test`, `test:angular`, `test:e2e:angular`, `api:check`, `i18n:validate`, and `openspec validate angular-adapter-parity --strict`), compare with the baseline, and verify no new failure

## 12. Composition and override API (deferred)

The current consumer is an internal app. It uses only the packaged `<docx-editor>` and its optional inputs. The composition API and the override mechanism (`docxSlot`, `docxDialogPart`, `asChild`, and `docxHyperlinkPart`) serve external hosts that build or replace parts of the UI, so new work on them waits. Keep the composition API, the overrides, and the composed example variant that already shipped.

Rules for tasks 8.3 to 10.6, to spend fewer tokens:

- Build each new part for `<docx-editor>` first. Export a part only when `<docx-editor>` needs it from another entry point.
- Do not add override templates, compound namespaces, or `inject*` helpers for host-built UI.
- Port only the Vue test claims that the packaged editor shows. Skip claims about composition, slots, and overrides.
- Mark a Vue export that only a composing host uses as `dropped` with the note `Deferred: composition API, see task 12.1.` Task 10.6 then passes.
- Test new parts in `examples/angular` through `<docx-editor>` and its optional inputs. Do not extend the composed variant.

- [x] 12.1 Add the composition API and the override mechanism to the parts that shipped without them after task 8.2, move the `Deferred: composition API` ledger rows back to `ported`, and port the composition and override claims of their Vue tests (added `injectEditorCaret`/`EditorCaret`, `injectChromeTranslate`/`ChromeTranslate`, `injectNavigationShift`, `injectScopedChromeAnchor`/`ScopedChromeAnchorPlacement`, `PANE_SECTIONS`/`paneSections`/`SHAPE_OUTLINE_DASHES`/`SHAPE_OUTLINE_WIDTHS`, Compare documents `docxDialogPart`/`docxDialogOutlet`/`preset`/`injectCompareDocumentsDialog`, `<docx-toolbar-add-comment>`, `<ng-template docxTitleBarLeft>`/`docxTitleBarRight`, and their specs; the Vue parity ledger was removed in phase 11)

## Workflow follow-up

- TODO(charts): this fork has no chart renderer since the `pro` package left, so the pages show each chart as a placeholder ("Chart not shown"). Until a renderer is installed, `chartsRenderable()` in `packages/core/src/editor/chart-chrome.ts` hides Insert > Chart and Edit chart, and the double press on a chart opens no pane. The `insertChart` command and the chart edits still work. Write a chart renderer in `core`, without code from `pro`, and install it with `installDrawingRenderers`. Then the chart chrome comes back without an adapter change.

- Archive this change after phase 11 merges, so that the `header-footer-editing` removal and the four new capability specs move into `openspec/specs/`.
- Publish a final `@docx-editor.dev/vue` release note that names `@docx-editor.dev/angular` as the replacement, if the Vue package was ever published from this fork.
