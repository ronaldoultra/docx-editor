# Angular adapter parity ledger

This ledger maps each `@docx-editor.dev/vue` export and each Vue test file to its Angular counterpart. `bun run check:angular-parity` (`scripts/check-angular-parity.mjs`) reads it. See design decision D6.

## Rules

- The export rows come from `docs/api/docx-editor-vue/index.api.md`. Exports with `@deprecated` or `@internal` have no row.
- The test rows come from the `*.test.ts` files under `packages/vue/test`.
- The status is `todo`, `ported`, or `dropped`.
- A `ported` row names its Angular counterpart: an export name, or a spec file path for a test.
- A `dropped` row gives its reason in the notes, for example "deprecated shell" or "Vue-only mechanism".
- For a test row, the notes name the Vue test claims that the Angular spec keeps.
- The Vue package can leave only when no row is `todo` (`bun run check:angular-parity --no-todo`).

## Exports

626 rows.

| Vue export | Kind | Angular counterpart | Status | Notes |
| --- | --- | --- | --- | --- |
| `acceptedOffsetFromText` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `AcceptedTextRange` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `acceptedTextRanges` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `AnchorHighlightAnimation` | re-export from core | `AnchorHighlightAnimation` | ported |  |
| `AnchorHighlightOptions` | re-export from core | `AnchorHighlightOptions` | ported |  |
| `BookmarkDialogFields` | interface | `BookmarkDialogFields` | ported |  |
| `CHART_TYPE_CHOICES` | re-export from core | `CHART_TYPE_CHOICES` | ported |  |
| `ChartColor` | re-export from core | `ChartColor` | ported |  |
| `ChartData` | re-export from core | `ChartData` | ported |  |
| `ChartFormat` | re-export from core | `ChartFormat` | ported |  |
| `ChartFormatChange` | re-export from core | `ChartFormatChange` | ported |  |
| `ChartInsert` | const | `DocxToolbarChartInsertComponent` | ported | `div[docxToolbarChartInsert]`. The menu lists `CHART_INSERT_CHOICES`. Content replaces the trigger icon in the toolbar. In the "⋯" panel, the part is a whole labeled row. Without a chart renderer (`chartsRenderable`), the part renders nothing. |
| `ChartInsertPartComponent` | interface |  | dropped | Dropped: the `docxSlot` static marker is a Vue mechanism. Angular reads the slot from the `docxSlot` template directive and the part selector. |
| `ChartInsertProps` | interface | `DocxToolbarChartInsertComponent` | ported | Input `className`. |
| `ChartPaneChange` | re-export from core | `ChartPaneChange` | ported |  |
| `ChartPartProps` | type | `ChartPartProps` | ported |  |
| `ChartSeriesColorsProps` | interface | `ChartSeriesColorsProps` | ported |  |
| `ChartTogglePartProps` | type | `ChartTogglePartProps` | ported | `icon` takes SVG path data; no `asChild`. |
| `ChartType` | re-export from core | `ChartType` | ported |  |
| `chartTypeLabelKey` | re-export from core | `chartTypeLabelKey` | ported |  |
| `CHROME_GROUPS` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `CHROME_MENUS` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `ChromeExportFormat` | re-export from core | `ChromeExportFormat` | ported |  |
| `ChromeExportHandlers` | re-export from core | `ChromeExportHandlers` | ported |  |
| `ChromeMenu` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `ChromeMenuEntry` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `ChromeMenuId` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `ChromeMenuItemEntry` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `ChromeMenuSeparatorEntry` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `chromeMenuSlots` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `ChromeMenuSubmenuEntry` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `ChromeSlotId` | re-export from core | `ChromeSlotId` | ported |  |
| `ChromeTranslate` | type | `DocxEditorTranslate` | ported | The same function type. |
| `ClearAnchorHighlightOptions` | re-export from core | `ClearAnchorHighlightOptions` | ported |  |
| `ClearRefreshHighlightsOptions` | re-export from core | `ClearRefreshHighlightsOptions` | ported |  |
| `ColorPick` | re-export from core | `ColorPick` | ported |  |
| `ColorPicker` | const | `DOCX_COLOR_PICKER`, `DocxColorPickerComponent` | ported | The parts are `div[docxColorPicker]`, `button[docxColorPickerTrigger]`, `<docx-color-picker-content>`, `<docx-color-picker-grid>`, `button[docxColorPickerSwatch]`, `<docx-color-picker-no-color>`, and `label[docxColorPickerHexInput]`. `DOCX_COLOR_PICKER` lists them for `imports`. |
| `ColorPickerCompound` | type |  | dropped | Dropped: Angular has no compound namespace object. `DOCX_COLOR_PICKER` lists the parts. |
| `ColorPickerContentProps` | interface | `DocxColorPickerContentComponent` | ported | Inputs `hexInput`, `inline`, and `ariaLabel`. Dropped: `container`, because an Angular host places the grid with its own overlay. |
| `ColorPickerHexInputProps` | interface | `DocxColorPickerHexInputComponent` | ported | Hosts set `class` on the label. |
| `ColorPickerNoColorProps` | interface | `DocxColorPickerNoColorComponent` | ported | Content replaces the button text. |
| `ColorPickerRootProps` | interface | `DocxColorPickerComponent` | ported | Inputs `value`, `noColor`, `automaticHex`, `themeHexes`, `disabled`, and `open`; outputs `pick` and `openChange`. Dropped: `asChild`, because the host element is the root, and `className`, because hosts set `class`. |
| `ColorPickerSwatchProps` | interface | `DocxColorPickerSwatchComponent` | ported | The `docxColorPickerSwatch` input is the pick; `hex` is the paint. |
| `ColorPickerTriggerProps` | interface | `DocxColorPickerTriggerComponent` | ported | The host button is the trigger, so `asChild` is dropped. Hosts set `aria-label`, `title`, and `class` on it. |
| `ColorPickerValue` | type | `ColorPickerValue` | ported |  |
| `commandForSlot` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `CompareDocumentsChromeHandlers` | re-export from core | `CompareDocumentsChromeHandlers` | ported |  |
| `CompareDocumentsDialogSession` | re-export from core | `CompareDocumentsDialogSession` | ported |  |
| `CompareDocumentsDialogValues` | interface | `CompareDocumentsDialogValues` | ported |  |
| `CompareDocumentsEngineErrorCode` | re-export from core | `CompareDocumentsEngineErrorCode` | ported |  |
| `CompareDocumentsErrorCode` | re-export from core | `CompareDocumentsErrorCode` | ported |  |
| `CompareDocumentsOutcome` | re-export from core | `CompareDocumentsOutcome` | ported |  |
| `CompareDocumentsRefusalReason` | re-export from core | `CompareDocumentsRefusalReason` | ported |  |
| `CompareDocumentsRequest` | re-export from core | `CompareDocumentsRequest` | ported |  |
| `composeFontConfiguration` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `composeFontOrigins` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `CONTENT_CONTROL_SLOTS` | const | `CONTENT_CONTROL_SLOTS` | ported |  |
| `ContentControlActionProps` | interface | `DocxContentControlPartDirective` | ported | The `remove` part template replaces the icon. |
| `ContentControlInspectorState` | interface | `ContentControlInspectorState` | ported |  |
| `ContentControlLock` | type | `ContentControlLock` | ported |  |
| `ContentControlPartProps` | interface | `DocxContentControlPartDirective` | ported | Inputs `className`, `styles`, `attributes`, `hidden`, `asChild`, and `keepContent` of a `docxContentControlPart` template. |
| `ContentControlProps` | interface | `DocxEditorContentControlComponent` | ported | Inputs `className`, `hidden`, and `preset`. |
| `ContentControlSlotId` | type | `ContentControlSlotId` | ported |  |
| `ContentControlWidgetDayProps` | interface | `DocxContentControlWidgetDayDirective` | ported | The input `docxContentControlWidgetDay` takes the day. |
| `ContentControlWidgetEntry` | interface | `ContentControlWidgetEntry` | ported |  |
| `ContentControlWidgetItemProps` | interface | `DocxContentControlWidgetItemDirective` | ported | The input `docxContentControlWidgetItem` takes the entry. |
| `ContentControlWidgetPictureProps` | interface | `DocxContentControlWidgetPictureDirective` | ported | Input `autoOpen`. The widget's `autoOpenPicture` input sets it on the packaged part. |
| `ContextMenuAnchor` | interface | `ContextMenuAnchor` | ported |  |
| `ContextMenuCellVerticalAlignment` | const | `DocxContextMenuCellAlignmentComponent` | ported | `docx-context-menu-cell-alignment`. |
| `ContextMenuCommandProps` | interface | `DocxContextMenuRowComponent` | ported | The inputs `labelKey`, `shortcutKey`, `icon` (Material Symbols paths), `className`, and `hidden`. |
| `ContextMenuContextValue` | interface |  | dropped | Dropped: the Vue context value is internal state. Angular parts read it with `injectContextMenuAnchor` and `injectContextMenuTarget`. |
| `ContextMenuCopy` | const | `DocxContextMenuRowComponent` | ported | `<docx-context-menu-row row="edit.copy">`. One component with a `row` input replaces the Vue component of each row. |
| `ContextMenuCopyFormatting` | const | `DocxContextMenuRowComponent` | ported | `<docx-context-menu-row row="format.copyFormatting">`. One component with a `row` input replaces the Vue component of each row. |
| `ContextMenuCut` | const | `DocxContextMenuRowComponent` | ported | `<docx-context-menu-row row="edit.cut">`. One component with a `row` input replaces the Vue component of each row. |
| `ContextMenuDelete` | const | `DocxContextMenuRowComponent` | ported | `<docx-context-menu-row row="edit.delete">`. One component with a `row` input replaces the Vue component of each row. |
| `ContextMenuDeleteTable` | const | `DocxContextMenuRowComponent` | ported | `<docx-context-menu-row row="table.deleteTable">`. One component with a `row` input replaces the Vue component of each row. |
| `ContextMenuDeleteTableColumn` | const | `DocxContextMenuRowComponent` | ported | `<docx-context-menu-row row="table.deleteColumn">`. One component with a `row` input replaces the Vue component of each row. |
| `ContextMenuDeleteTableRow` | const | `DocxContextMenuRowComponent` | ported | `<docx-context-menu-row row="table.deleteRow">`. One component with a `row` input replaces the Vue component of each row. |
| `ContextMenuInsertColumnLeft` | const | `DocxContextMenuRowComponent` | ported | `<docx-context-menu-row row="table.insertColumnLeft">`. One component with a `row` input replaces the Vue component of each row. |
| `ContextMenuInsertColumnRight` | const | `DocxContextMenuRowComponent` | ported | `<docx-context-menu-row row="table.insertColumnRight">`. One component with a `row` input replaces the Vue component of each row. |
| `ContextMenuInsertRowAbove` | const | `DocxContextMenuRowComponent` | ported | `<docx-context-menu-row row="table.insertRowAbove">`. One component with a `row` input replaces the Vue component of each row. |
| `ContextMenuInsertRowBelow` | const | `DocxContextMenuRowComponent` | ported | `<docx-context-menu-row row="table.insertRowBelow">`. One component with a `row` input replaces the Vue component of each row. |
| `ContextMenuItem` | const | `DocxContextMenuItemComponent` | ported | `docx-context-menu-item`. The Vue `onSelect` is the `activate` output. |
| `ContextMenuItemProps` | interface | `DocxContextMenuItemComponent` | ported | Inputs `label`, `icon`, `shortcut`, `disabled`, `reason` (Vue `disabledReason`), `active`, `className`, and the `activate` output. |
| `ContextMenuMergeCells` | const | `DocxContextMenuRowComponent` | ported | `<docx-context-menu-row row="table.mergeCells">`. One component with a `row` input replaces the Vue component of each row. |
| `ContextMenuPaste` | const | `DocxContextMenuRowComponent` | ported | `<docx-context-menu-row row="edit.paste">`. One component with a `row` input replaces the Vue component of each row. |
| `ContextMenuPasteFormatting` | const | `DocxContextMenuRowComponent` | ported | `<docx-context-menu-row row="format.pasteFormatting">`. One component with a `row` input replaces the Vue component of each row. |
| `ContextMenuPasteWithoutFormatting` | const | `DocxContextMenuRowComponent` | ported | `<docx-context-menu-row row="edit.pasteWithoutFormatting">`. One component with a `row` input replaces the Vue component of each row. |
| `ContextMenuRefreshToc` | const | `DocxContextMenuRowComponent` | ported | `<docx-context-menu-row row="toc.refresh">`. One component with a `row` input replaces the Vue component of each row. |
| `ContextMenuRefreshTocPageNumbers` | const | `DocxContextMenuRowComponent` | ported | `<docx-context-menu-row row="toc.refreshPageNumbers">`. One component with a `row` input replaces the Vue component of each row. |
| `ContextMenuRemoveToc` | const | `DocxContextMenuRowComponent` | ported | `<docx-context-menu-row row="toc.remove">`. One component with a `row` input replaces the Vue component of each row. |
| `ContextMenuSelectAll` | const | `DocxContextMenuRowComponent` | ported | `<docx-context-menu-row row="edit.selectAll">`. One component with a `row` input replaces the Vue component of each row. |
| `ContextMenuSelectTable` | const | `DocxContextMenuRowComponent` | ported | `<docx-context-menu-row row="table.selectTable">`. One component with a `row` input replaces the Vue component of each row. |
| `ContextMenuSplitCell` | const | `DocxContextMenuRowComponent` | ported | `<docx-context-menu-row row="table.splitCell">`. The row shows in a table inside an editor root, and opens the root's split cells dialog. A `splitCellHandler` replaces the opener. |
| `ContextMenuStart` | const | `DocxContextMenuStartComponent` | ported | `docx-context-menu-start`. The menu adds one separator below all starts, and only when a start has rows. |
| `ContextMenuStartProps` | interface | `DocxContextMenuStartComponent` | ported | The rows are projected content. |
| `ContextMenuTableRowProps` | interface | `DocxContextMenuRowComponent` | ported | The input `destructive` on a table row. |
| `createDocumentRefresh` | re-export from core | `createDocumentRefresh` | ported |  |
| `createFontSource` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `DEFAULT_FONT` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `DEFAULT_WATERMARK_PRESETS` | const | `DEFAULT_WATERMARK_PRESETS` | ported |  |
| `deferFonts` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `defineFontResolver` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `definePopup` | function |  | dropped | Vue-only mechanism: an Angular registry entry is a component class, which needs no adapter. `DocxEditorPopup` takes the class. |
| `DialogCustomizationProps` | interface | `DialogCustomizationProps`, `DocxEditorDialogBase` | ported | `style` is `styles`. Vue `children` is the dialog's content. The open-and-close dialogs (page setup, paragraph, watermark) take these inputs from `DocxEditorDialogBase`. Added: `docxDialogOutlet` renders a packaged part, such as `field:spaceBefore` or `preview`, in a host's layout. |
| `DialogPartProps` | interface | `DialogPartProps`, `DocxDialogPartDirective` | ported | The props are the inputs of an `ng-template docxDialogPart` inside the dialog. `style` is `styles`, and `id`, `title`, `aria-*`, and `data-*` go in `attributes`. The template replaces the part's content; with `asChild` it replaces the element, and `docxDialogApply`, `docxDialogCancel`, `docxDialogReset`, and `docxDialogField` wire the host's element. Added: `keepContent`. |
| `DocumentOpenFailure` | re-export from core | `DocumentOpenFailure` | ported |  |
| `DocumentOpenFailureReason` | re-export from core | `DocumentOpenFailureReason` | ported |  |
| `DocumentOutline` | const | `DocxDocumentOutlineComponent` | ported | `nav[docxDocumentOutline]`, with no engine. Inputs `headings`, `topOffset`, `scrollLeft`, and `leftOffset`. Vue `onHeadingClick` and `onClose` are the outputs `headingClick` and `closed`. |
| `DocumentRefresh` | re-export from core | `DocumentRefresh` | ported |  |
| `DocumentRefreshError` | re-export from core | `DocumentRefreshError` | ported |  |
| `DocumentRefreshState` | re-export from core | `DocumentRefreshState` | ported |  |
| `DocumentSearchFindOptions` | re-export from core | `DocumentSearchFindOptions` | ported |  |
| `DocumentSearchHighlight` | re-export from core | `DocumentSearchHighlight` | ported |  |
| `DocumentSearchNavigateOptions` | re-export from core | `DocumentSearchNavigateOptions` | ported |  |
| `DocumentSearchOptions` | re-export from core | `DocumentSearchOptions` | ported |  |
| `DocumentStyleSummary` | type |  | dropped | Dropped: only the deprecated Vue `ToolbarProps` uses it, and that interface has no row. |
| `DocxDocument` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `DocxEditor` | const |  | dropped | Dropped: Angular has no compound namespace object. `<docx-editor>` is `DocxEditorComponent`, and each composition part is a standalone component. |
| `DocxEditorAuthorStyle` | const | `DocxEditorAuthorStyleDirective` | ported | `<docx-editor-author-style>`, inside `<docx-editor>` or a `docxEditorRoot`. Changed: outside a root it throws, as `docxEditorUnsupportedElement` does; Vue renders nothing. |
| `DocxEditorAuthorStyleProps` | interface | `DocxEditorAuthorStyleDirective` | ported | Inputs `author` (required), `color`, `background`, `activeBackground`, `spanClassName`, and `avatarUrl`. |
| `DocxEditorBookmarkDialog` | const | `DocxEditorBookmarkDialogComponent` | ported | `<docx-editor-bookmark-dialog>`. The Vue compound parts are `docxDialogPart` templates: `apply` (Add), `delete`, `goto`, `keepfirst`, and the fields `name`, `list`, `sortBy`, and `showHidden`. |
| `DocxEditorBookmarkDialogProps` | interface | `DocxEditorDialogBase` | ported | Inputs `open` (default `true`), `closeHandler`, `className`, `styles`, and `preset`, and the `closed` output in the place of `onClose`. |
| `DocxEditorChartAxes` | const | `DocxEditorChartAxesComponent` | ported | Element `<docx-chart-axes>`. |
| `DocxEditorChartCategoryAxisTitle` | const | `DocxEditorChartCategoryAxisTitleComponent` | ported | Element `<docx-chart-category-axis-title>`. |
| `DocxEditorChartData` | const | `DocxEditorChartDataComponent` | ported | Element `<docx-chart-data>`. |
| `DocxEditorChartDataLabels` | const | `DocxEditorChartDataLabelsComponent` | ported | Element `<docx-chart-data-labels>`. |
| `DocxEditorChartGridlines` | const | `DocxEditorChartGridlinesComponent` | ported | Element `<docx-chart-gridlines>`. |
| `DocxEditorChartLegend` | const | `DocxEditorChartLegendComponent` | ported | Element `<docx-chart-legend>`. |
| `DocxEditorChartPane` | const | `DocxEditorChartPaneComponent` | ported | `div[docxEditorChartPane]`. |
| `DocxEditorChartPaneProps` | interface | `DocxEditorChartPaneProps` | ported |  |
| `DocxEditorChartSeriesColors` | const | `DocxEditorChartSeriesColorsComponent` | ported | Element `<docx-chart-series-colors>`. |
| `DocxEditorChartTitle` | const | `DocxEditorChartTitleComponent` | ported | Element `<docx-chart-title>`. |
| `DocxEditorChartType` | const | `DocxEditorChartTypeComponent` | ported | Element `<docx-chart-type>`. |
| `DocxEditorChartValueAxisTitle` | const | `DocxEditorChartValueAxisTitleComponent` | ported | Element `<docx-chart-value-axis-title>`. |
| `DocxEditorChildren` | type |  | dropped | Vue-only mechanism: a `VNode` type. An Angular host projects content into the component. |
| `DocxEditorColorByChangeType` | const | `DocxEditorColorByChangeTypeDirective` | ported | `<docx-editor-color-by-change-type>`, inside `<docx-editor>` or a `docxEditorRoot`. |
| `DocxEditorCompareDocumentsDialog` | const | `DocxEditorCompareDocumentsDialogComponent` | ported | `<docx-editor-compare-documents-dialog>`. The root renders it for each engine session, unless the `compareDocuments` popup entry replaces it. The part namespace is deferred: composition API, see task 12.1. |
| `DocxEditorCompareDocumentsDialogProps` | interface | `DocxEditorCompareDocumentsDialogComponent` | ported | Inputs `session`, `className`, and `styles`. `children` and `preset` are deferred: composition API, see task 12.1. |
| `DocxEditorContent` | const | `DocxEditorContentComponent` | ported |  |
| `DocxEditorContentControl` | const | `DocxEditorContentControlComponent` | ported | `<docx-editor-content-control>`, the inspector. The packaged `<docx-editor>` renders it as the `contentControl` popup. The `contentControl.inspector` toolbar slot renders `DocxToolbarContentControlInspectorComponent`, which opens it. |
| `DocxEditorContentControlNamespace` | interface | `DocxContentControlPartDirective`, `DocxContentControlCloseDirective`, `DocxContentControlRemoveDirective` | ported | Vue `Header`, `Fields`, and `Remove` are part names of a `docxContentControlPart` template. The wiring directives wire a host's `asChild` element. |
| `DocxEditorContentControlWidget` | const | `DocxEditorContentControlWidgetComponent` | ported | `<docx-editor-content-control-widget>`. Name it as the `contentControlWidget`, `contentControlCheckbox`, or `contentControlPicture` registry entry. Vue children that replace the arrangement are `[preset]="false"` with projected content. |
| `DocxEditorContentControlWidgetNamespace` | interface | `DocxContentControlWidgetPartComponent`, `DocxContentControlWidgetPartDirective`, `DocxContentControlWidgetDayDirective`, `DocxContentControlWidgetItemDirective`, `DocxContentControlWidgetPreviousMonthDirective`, `DocxContentControlWidgetNextMonthDirective`, `DocxContentControlWidgetTodayDirective`, `DocxContentControlWidgetApplyDirective`, `DocxContentControlWidgetCancelDirective`, `DocxContentControlWidgetPictureDirective` | ported | The Vue statics are part names (`ContentControlWidgetPartName`). `<docx-editor-content-control-widget-part name="…">` renders a packaged part in a host arrangement. The wiring directives wire a host's `asChild` element. |
| `DocxEditorContentControlWidgetPartProps` | interface | `DocxContentControlWidgetPartDirective` | ported | Inputs `className`, `styles`, `attributes` (`data-*`, `id`, `aria-*`), `hidden`, `asChild`, and `keepContent`. |
| `DocxEditorContentControlWidgetProps` | interface | `DocxEditorContentControlWidgetComponent` | ported | Inputs `session`, `className`, `preset`, and `autoOpenPicture`. `style` is a host binding. |
| `DocxEditorContentProps` | interface | `DocxEditorContentComponent` | ported | Angular hosts set `class` on the host element. |
| `DocxEditorContextMenu` | const | `DocxEditorContextMenuComponent` | ported | `div[docxEditorContextMenu]`. Overrides are `ng-template[docxContextMenuRow]` (`DocxContextMenuRowDirective`) and `ng-template[docxSlot]`. The Add comment row ports with the review rail in task 10.1d. |
| `DocxEditorContextMenuNamespace` | interface |  | dropped | Dropped: Angular has no compound namespace object. Each part is a standalone component. The menu bar parts (`docx-menu-item`, `docx-menu-submenu`, `docxMenuRow`, `docxMenuSeparator`, `docxMenuGroup`) also work in the context menu. |
| `DocxEditorContextMenuProps` | interface | `DocxEditorContextMenuComponent` | ported | Inputs `preset`, `disabled`, `t`, `className`, `splitCellHandler`, and the `openChange` output (Vue `onOpenChange`). The `contextMenu` input of `<docx-editor>` takes the same options as `DocxEditorContextMenuOptions`, with `onOpenChange` for the output. |
| `DocxEditorDocumentOutline` | const | `DocxEditorDocumentOutlineComponent` | ported | `<docx-editor-document-outline>`, fed by the enclosing root. It renders nothing while no document is open. |
| `DocxEditorDocumentOutlineProps` | interface | `DocxEditorDocumentOutlineComponent` | ported | Inputs `topOffset` and `leftOffset`. Vue `onClose` is the `closed` output. |
| `DocxEditorEquation` | const | `DocxEditorEquationComponent` | ported | `<docx-editor-equation>`; the packaged `<docx-editor>` shows it unless its `popups` input or a provided `DOCX_EDITOR_POPUPS` sets `equation`. |
| `DocxEditorExportDialog` | const | `DocxEditorExportDialogComponent` | ported | `<docx-editor-export-dialog>`. `[preset]="false"` and projected content replace the Vue `children` and default slot. `DocxEditor.ExportDialog` has no Angular counterpart: import the component. |
| `DocxEditorExportDialogProps` | interface | `DocxEditorExportDialogComponent` | ported | Inputs `open`, `format`, `pending`, `error`, `closeHandler`, `className`, `styles`, and `preset`, and the `closed` output. `onClose` is `closeHandler`, and `style` is `styles`. |
| `DocxEditorFontNotice` | const | `DocxEditorFontNoticeComponent` | ported | `<docx-editor-font-notice>`. The packaged `<docx-editor>` renders it below the chrome band. |
| `DocxEditorFontNoticeProps` | interface | `DocxEditorFontNoticeComponent` | ported | Inputs `className`, `styles`, and `t`. |
| `DocxEditorHeaderFooterChrome` | const | `DocxEditorHeaderFooterChromeComponent` | ported | `<docx-editor-header-footer-chrome>`. Put it in the viewport. The packaged `<docx-editor>` shows it with its chrome. |
| `DocxEditorHeaderFooterChromeProps` | interface | `DocxEditorHeaderFooterChromeComponent` | ported | Input `className`. |
| `DocxEditorHorizontalRuler` | const | `DocxEditorHorizontalRulerComponent` | ported | `<docx-editor-horizontal-ruler>`. It applies a margin drag to the section at the caret and an indent drag or key to the paragraphs at the caret, each as one undo step. An indent drag applies nothing when the selection moved during the drag. It follows the horizontal scroll of the viewport. |
| `DocxEditorHyperLink` | const | `DocxEditorHyperlinkComponent` | ported | `<docx-editor-hyperlink>`. Put it inside the viewport, or name it as the `hyperlink` entry of the popup registry. The parts are `docxHyperlinkPart` templates. The packaged `<docx-editor>` shows it unless `hyperlinkPopup` is `false` or a registry sets `hyperlink`. |
| `DocxEditorHyperLinkNamespace` | interface | `DocxHyperlinkPartDirective`, `DocxHyperlinkUrlDirective`, `DocxHyperlinkCopyDirective`, `DocxHyperlinkEditDirective`, `DocxHyperlinkUnlinkDirective`, `DocxHyperlinkApplyDirective`, `DocxHyperlinkCancelDirective` | ported | Vue `Url`, `Copy`, `Edit`, `Unlink`, `Fields`, `Error`, `Apply`, and `Cancel` are part names of a `docxHyperlinkPart` template. The wiring directives wire a host's `asChild` element. `Fields` and `Error` have no wiring directive. |
| `DocxEditorImageAltTextPopup` | const | `DocxEditorImageAltTextPopupComponent` | ported | `<docx-editor-image-alt-text-popup>`; the `image.altText` button renders it, and the `imageAltText` registry entry replaces it. |
| `DocxEditorImageAltTextPopupProps` | interface | `DocxEditorImageAltTextPopupComponent` | ported | The inputs `panelId`, `value`, `valueChangeHandler`, `applyHandler`, `closeHandler`, `enabled`, and `className`. Vue `anchorRef` is not needed: the popup renders inside the part. |
| `DocxEditorImageInsertErrorDialog` | const | `DocxEditorImageInsertErrorDialogComponent` | ported | `<docx-editor-image-insert-error-dialog>`, an `alertdialog`. |
| `DocxEditorImageInsertErrorDialogProps` | interface | `DocxEditorImageInsertErrorDialogComponent` | ported | The inputs `message`, `closeHandler`, `className`, `styles`, and `preset` (Vue `children`), and the `closed` output. |
| `DocxEditorImagePropertiesDialog` | const | `DocxEditorImagePropertiesDialogComponent` | ported | `<docx-editor-image-properties-dialog>`. The root renders it for the `image.properties` button, through the dialog host. |
| `DocxEditorImagePropertiesDialogProps` | interface | `DocxEditorImagePropertiesDialogComponent` | ported | The inputs of `DocxEditorDialogBase` (`open`, `closeHandler`, `className`, `styles`, `preset`) and the `closed` output. Vue `triggerRef` is the dialog host, which gives the focus back. The draft type is `ImagePropertiesDialogFields`. |
| `DocxEditorInvalidTextFormFieldDialog` | const | `DocxEditorInvalidTextFormFieldDialogComponent` | ported | `<docx-editor-invalid-text-form-field-dialog>`. Give it as the `invalidTextFormField` popup entry. |
| `DocxEditorInvalidTextFormFieldDialogProps` | interface | `DocxEditorInvalidTextFormFieldDialogComponent` | ported | Inputs `session`, `className`, `styles`, and `preset`. With `preset` set to `false`, the projected content replaces the packaged message, as the Vue `children` do. |
| `DocxEditorLoading` | const | `DocxEditorLoadingComponent` | ported | `<docx-editor-loading>`. The `indicator` slot becomes an `ng-template[docxLoadingIndicator]` or the `indicator` input, and the default slot becomes an `ng-template[docxLoadingScreen]`. The packaged `<docx-editor>` renders it with `overlay` in its workspace row, and takes a `docxLoadingIndicator` template too. |
| `DocxEditorLoadingComponent` | interface | `DocxEditorLoadingComponent` | ported | The `Spinner` member is the separate `DocxEditorLoadingSpinnerComponent`. |
| `DocxEditorLoadingProps` | interface | `DocxEditorLoadingComponent` | ported | Inputs `when`, `overlay`, `className`, `styles`, and `indicator`. The slots are the `DocxLoadingIndicatorDirective` and `DocxLoadingScreenDirective` templates. |
| `DocxEditorLoadingSpinner` | const | `DocxEditorLoadingSpinnerComponent` | ported | `<docx-editor-loading-spinner>`. |
| `DocxEditorLoadingSpinnerProps` | interface | `DocxEditorLoadingSpinnerComponent` | ported | Input `className`. |
| `DocxEditorMenu` | const | `DocxEditorMenuComponent` | ported | `div[docxEditorMenu]`. The compound members are standalone parts (`docx-menu`, `docx-menu-item`, `docx-menu-submenu`, `docxMenuRow`, `docxMenuSeparator`, `docxMenuGroup`, `docx-menu-reviewers`) and `docxSlot` row overrides, see D3. A host `docx-menu` with a registry id in a plain `menu` attribute replaces that menu in place. |
| `DocxEditorMenuNamespace` | interface |  | dropped | Dropped: Angular has no compound namespace object. Each menu part is a standalone component with its own selector, and the pinned parts (`Menu.File`, `Menu.Save`, `Menu.PageSetup`, and the rest) are `<docx-menu menu="file">` and `<docx-menu-item slotId="file.save">`. |
| `DocxEditorMenuProps` | interface | `DocxEditorMenuComponent` | ported | Inputs `preset`, `overflow`, `t`, `fileName`, `openHandler`, `saveHandler`, `pageSetupHandler`, `paragraphDialogHandler`, `watermarkDialogHandler`, `reportIssueHandler`, `reportIssue`, and the `openFile` output. `className` is the host `class`. `exporters` and `printSettings` are inputs since task 6.5, and `DocxEditorMenuOptions` has the same fields. Without a handler, the page setup, paragraph, and watermark rows open the root's dialogs (task 6.3). The `menu` input of `<docx-editor>` takes the same options as `DocxEditorMenuOptions`, with `onOpenFile` for the output. |
| `DocxEditorNamespace` | interface |  | dropped | Dropped: Angular has no compound namespace object. `<docx-editor>` is `DocxEditorComponent`, and each composition part is a standalone component. |
| `DocxEditorNavigation` | const | `DocxEditorNavigationComponent` | ported | `<docx-editor-navigation>`. Put it in the viewport. The default parts are the header, the tabs, and the Headings, Find, and Go to panels. Content replaces them. |
| `DocxEditorNavigationNamespace` | interface |  | dropped | Dropped: Angular has no compound namespace object. Each part is a standalone attribute component, such as `div[docxNavigationHeader]`. |
| `DocxEditorNavigationProps` | interface | `DocxEditorNavigationComponent` | ported | Inputs `t`, `toggle` (a boolean: a custom disc is `button[docxNavigationToggle]` with content), `searchHighlight`, `findShortcut`, `goToShortcut`, `paneWidth`, `defaultOpen`, `defaultTab`, `open`, and `tab`, and the outputs `openChange` and `tabChange` (Vue `onOpenChange` and `onTabChange`), so `[(open)]` and `[(tab)]` work. Hosts set `class` and `style` on the element. In `<docx-editor>`, the `navigation` input takes the same fields as a `DocxEditorNavigationOptions` object, with `onOpenChange` and `onTabChange` for the outputs. |
| `DocxEditorNotePreview` | const | `DocxEditorNotePreviewComponent` | ported | `<docx-editor-note-preview>`. The notes chrome renders it, or the `notePreview` registry entry. |
| `DocxEditorNotePreviewProps` | interface | `DocxEditorNotePreviewComponent` | ported | Inputs `scopeId`, `text`, `x`, `y`, and `className`. |
| `DocxEditorNotePropertiesDialog` | const | `DocxEditorNotePropertiesDialogComponent` | ported | `<docx-editor-note-properties-dialog>`. The notes chrome renders it, or the `noteProperties` registry entry. |
| `DocxEditorNotePropertiesDialogProps` | interface | `DocxEditorNotePropertiesDialogComponent` | ported | Inputs `closeHandler` and `applyHandler` for `onClose` and `onApply`. |
| `DocxEditorNotesChrome` | const | `DocxEditorNotesChromeComponent` | ported | `<docx-editor-notes-chrome>`. Put it in the viewport. The packaged `<docx-editor>` shows it with its chrome. |
| `DocxEditorNotesChromeProps` | interface | `DocxEditorNotesChromeComponent` | ported | Input `className`. |
| `DocxEditorNotesContextMenu` | const | `DocxEditorNotesContextMenuComponent` | ported | `<docx-editor-notes-context-menu>`. The notes chrome renders it, or the `notesContextMenu` registry entry. |
| `DocxEditorNotesContextMenuProps` | interface | `DocxEditorNotesContextMenuComponent` | ported | The same inputs. The `on*` callbacks are the inputs `deleteHandler`, `convertHandler`, `convertAllHandler`, `openPropertiesHandler`, and `closeHandler`. |
| `DocxEditorOpenFailure` | const | `DocxEditorOpenFailureComponent` | ported | `<docx-editor-open-failure>`. The packaged `<docx-editor>` renders it, with and without chrome. |
| `DocxEditorOpenFailureAction` | const | `DocxOpenFailureActionDirective` | ported | The `docxOpenFailureAction` attribute on a `button` or a link. It styles the host element, so it needs no `asChild`. |
| `DocxEditorOpenFailureActionProps` | interface | `DocxOpenFailureActionDirective` | ported | Inputs `variant` and `dismiss`. The directive goes on your own element, so `asChild` and `children` are not inputs. |
| `DocxEditorOpenFailureComponent` | interface | `DocxEditorOpenFailureComponent` | ported | Angular has no static `Action`: import `DocxOpenFailureActionDirective`. |
| `DocxEditorOpenFailureContext` | interface | `DocxEditorOpenFailureContext` | ported | The templates receive `DocxOpenFailureTemplateContext`: the same members, and the whole context as `$implicit`. |
| `DocxEditorOpenFailureMessage` | type | `DocxEditorOpenFailureMessage` | ported | A string, a function of the failure, or a `TemplateRef` in the place of Vue content. |
| `DocxEditorOpenFailureProps` | interface | `DocxEditorOpenFailureComponent` | ported | Inputs `title`, `message`, `showCode`, `closeLabel`, `showClose`, `actions`, `content` (Vue `children`), `className`, `styles` (Vue `style`), and `t`; the `dismiss` output (Vue `onDismiss`). The slots are the `DocxOpenFailureActionsDirective` and `DocxOpenFailureContentDirective` templates, which win over the `actions` and `content` inputs. |
| `DocxEditorPageNumber` | const | `DocxEditorPageNumberComponent` | ported | `<docx-editor-page-number>`. Inside `<docx-editor-viewport>`, it moves its readout into the viewport's parent element. The packaged `<docx-editor>` renders it beside the viewport in its workspace row. |
| `DocxEditorPageNumberProps` | interface | `DocxEditorPageNumberComponent` | ported | Inputs `className` and `styles`. |
| `DocxEditorPageSetupDialog` | const | `DocxEditorPageSetupDialogComponent` | ported | `<docx-editor-page-setup-dialog>`. The Vue compound parts are `docxDialogPart` templates and `docxDialogOutlet`. |
| `DocxEditorPageSetupDialogProps` | interface | `DocxEditorDialogBase` | ported | Inputs `open` (default `true`), `closeHandler`, `className`, `styles`, and `preset`, and the `closed` output in the place of `onClose`. |
| `DocxEditorPaneSections` | const | `DocxEditorPaneSectionsComponent` | ported | Element `<docx-editor-pane-sections>` with the inputs `pane`, `sections`, and `filter`. |
| `DocxEditorPaneSectionsProps` | interface | `DocxEditorPaneSectionsProps` | ported |  |
| `DocxEditorParagraphDialog` | const | `DocxEditorParagraphDialogComponent` | ported | `<docx-editor-paragraph-dialog>`. The Vue compound parts are `docxDialogPart` templates and `docxDialogOutlet`. Changed: Clear all sets `clearedAllTabStops`, so a cleared list that equals the seed is still a decision. |
| `DocxEditorParagraphDialogProps` | interface | `DocxEditorDialogBase` | ported | Inputs `open` (default `true`), `closeHandler`, `className`, `styles`, and `preset`, and the `closed` output in the place of `onClose`. |
| `DocxEditorPopup` | type | `DocxEditorPopup` | ported | A component class, a `DocxEditorPopupEntry` (`{ component, inputs }`), or `false`, in the place of a render function. The editor renders the class and sets its inputs, such as `session`. |
| `DocxEditorPopups` | interface | `DocxEditorPopups` | ported | Has `contentControlWidget`, `contentControlCheckbox`, `contentControlPicture`, `invalidTextFormField`, `hyperlink`, `contentControl`, `equation`, `contextMenu`; `DOCX_EDITOR_POPUPS` and `provideDocxEditorPopups()` provide it, and the root's `popups` input replaces single entries. Since task 6.3: `pageSetup`, `paragraph`, and `watermark`, with the input `closeHandler`. Since task 6.4: `bookmark`, `splitCell`, and `textFormField`. Since task 6.5: `export` and `print`. Since task 8.1: `imageInsertError`, `imageProperties`, and `imageAltText`. Since task 9.2: `noteProperties`, `notesContextMenu`, and `notePreview`. Since task 9.3: the packaged `<docx-editor>` renders `<docx-editor-content-control>` for an omitted `contentControl` entry, and `DocxEditorContentControlWidgetComponent` is the packaged component for the three widget entries. Since task 10.2: `revisionMarkup`, with the input `session`. Since task 10.3: `compareDocuments`, with the input `session`. Since task 6.7: the `popups` input of `<docx-editor>`, over the packaged hyperlink and equation popups. |
| `DocxEditorPrintDialog` | const | `DocxEditorPrintDialogComponent` | ported | `<docx-editor-print-dialog>`. `[preset]="false"` and projected content replace the Vue `children` and default slot. `DocxEditor.PrintDialog` has no Angular counterpart: import the component. |
| `DocxEditorPrintDialogProps` | interface | `DocxEditorPrintDialogComponent` | ported | Inputs `open`, `pending`, `error`, `url`, `choosing`, `settings`, `closeHandler`, `settingsChangeHandler`, `printHandler`, `className`, `styles`, and `preset`, and the outputs `closed`, `settingsChange`, and `printRequest`. `onSettingsChange` is `settingsChangeHandler`, and `onPrint` is `printHandler`. |
| `DocxEditorProps` | interface | `DocxEditorComponent` | ported | Has `document`, `chrome`, `title` (a `model`, so `[(title)]`; Vue `onTitleChange` is the `titleChange` output, and the title is always editable), `menu`, `contextMenu`, `mode`, `colorMode`, `i18n`, `translate` (Vue `t`), `locale`, `author`, `zoom`, `zoomMode`, `fieldResults`, `contentLockPolicy`, `lockedControlNavigation`, `fonts`, `fontShaping`, `modules`, `imageDecodePort`, and the outputs `ready`, `change`, `selectionChange`, `error`, `openFailure`, `fontError`. Vue `onSave` and `onOpen` are `saveHandler` and `openHandler` in `[menu]`. Since task 6.7: `popups` (a `contextMenu` entry replaces the packaged context menu) and `hyperlinkPopup`. Since task 7.3: `navigation` (`true`, `false`, or a `DocxEditorNavigationOptions` object; the pane shows only with `chrome`). Since task 9.5b: the open-failure dialog renders by default. Since task 9.6: `rulers` (shown only with `chrome`) and the `openFailure` input (`true`, `false`, or a `DocxEditorOpenFailureOptions` object; the `openFailure` output keeps its name), and the Vue `openFailureActions` slot is a `docxOpenFailureActions` template inside the element. Since task 10.4: `revisionMarkup`, `reviewDisplayMode`, and the `revisionMarkupChange` output. Not kept: the `titleBarLeft` and `titleBarRight` slots (Deferred: composition API, see task 12.1), and `class`, which hosts set on the element. |
| `DocxEditorRef` | interface | `DocxEditorComponent` | ported | The methods `load`, `save`, `getDocumentHandle`, `getEditor`, `focus`, `exec`, and `snapshot` are on the component instance. `save` rejects without an engine. |
| `DocxEditorRefCallback` | type |  | dropped | Vue-only mechanism: a template ref callback. Angular reads an element with `viewChild`. |
| `DocxEditorRevisionMarkup` | const | `DocxEditorRevisionMarkupDirective` | ported | `<docx-editor-revision-markup>`, inside `<docx-editor>` or a `docxEditorRoot`. The settings that it omits stay uncontrolled. Outside a root it applies nothing. |
| `DocxEditorRevisionMarkupDialog` | const | `DocxEditorRevisionMarkupDialogComponent` | ported | `<docx-editor-revision-markup-dialog>`. The root renders it for each engine session, unless the `revisionMarkup` popup entry replaces it. The Vue compound parts are `docxDialogPart` templates and `docxDialogOutlet`. |
| `DocxEditorRevisionMarkupDialogProps` | interface | `DocxEditorRevisionMarkupDialogComponent` | ported | Inputs `session`, `className`, `styles`, and `preset`. |
| `DocxEditorRevisionMarkupProps` | interface | `DocxEditorRevisionMarkupDirective` | ported | Inputs `insertions`, `deletions`, `movedFrom`, `movedTo`, `formatting`, `changedLines`, `cells`, `trackMoves`, and `trackFormatting`; Vue `onRevisionMarkupChange` is the `revisionMarkupChange` output. |
| `DocxEditorRoot` | const | `DocxEditorRootDirective` | ported | Directive `docxEditorRoot`. The props and listeners rows track the inputs and outputs that are still missing. |
| `DocxEditorRootListeners` | interface | `DocxEditorRootDirective` | ported | The `ready`, `change`, `fontError`, `selectionChange`, `error`, and `openFailure` outputs. Since task 10.2: `revisionMarkupChange`. |
| `DocxEditorRootProps` | interface | `DocxEditorRootDirective` | ported | Has `document`, `mode`, `colorMode`, `locale`, `translate`, `author`, `fonts`, `fontShaping`, `imageDecodePort`, `modules`, `zoom`, `zoomMode`, `fieldResults`, `contentLockPolicy`, `lockedControlNavigation`, `popups`. Since task 10.2: `revisionMarkup`. Since task 10.4: `reviewDisplayMode`. Since task 10.6: `tableInteractionLabel`, which defaults to `translate`, so `<docx-editor>` names the table furniture in its catalog, as the Vue `DocxEditor` does (`packages/angular/src/lib/table-labels.spec.ts`). |
| `DocxEditorRulerProps` | interface | `DocxEditorHorizontalRulerComponent`, `DocxEditorVerticalRulerComponent` | ported | Inputs `unit`, `className`, and `styles` (Vue `style`) on both rulers. |
| `DocxEditorShapeFill` | const | `DocxEditorShapeFillComponent` | ported | Element `<docx-shape-fill>`. |
| `DocxEditorShapeFillTransparency` | const | `DocxEditorShapeFillTransparencyComponent` | ported | Element `<docx-shape-fill-transparency>`. |
| `DocxEditorShapeOutlineColor` | const | `DocxEditorShapeOutlineColorComponent` | ported | Element `<docx-shape-outline-color>`. |
| `DocxEditorShapeOutlineDash` | const | `DocxEditorShapeOutlineDashComponent` | ported | Element `<docx-shape-outline-dash>`. |
| `DocxEditorShapeOutlineWidth` | const | `DocxEditorShapeOutlineWidthComponent` | ported | Element `<docx-shape-outline-width>`. |
| `DocxEditorShapePane` | const | `DocxEditorShapePaneComponent` | ported | `div[docxEditorShapePane]`. |
| `DocxEditorShapePaneProps` | interface | `DocxEditorShapePaneProps` | ported |  |
| `DocxEditorSidePanel` | const | `DocxEditorSidePanelComponent` | ported | `aside[docxEditorSidePanel]`. Content replaces the packaged panes. |
| `DocxEditorSidePanelProps` | interface | `DocxEditorSidePanelProps` | ported | Changed: Vue `onClose` is the `closable` input and the `closeRequest` output. Hosts set `class` on the element. |
| `DocxEditorSplitCellDialog` | const | `DocxEditorSplitCellDialogComponent` | ported | `<docx-editor-split-cell-dialog>`. The Vue compound parts are `docxDialogPart` templates and `docxDialogOutlet`. |
| `DocxEditorSplitCellDialogProps` | interface | `DocxEditorDialogBase` | ported | Inputs `open` (default `true`), `closeHandler`, `className`, `styles`, and `preset`, and the `closed` output in the place of `onClose`. |
| `DocxEditorTextFormFieldDialog` | const | `DocxEditorTextFormFieldDialogComponent` | ported | `<docx-editor-text-form-field-dialog>`. The Vue compound parts are `docxDialogPart` templates and `docxDialogOutlet`. |
| `DocxEditorTextFormFieldDialogProps` | interface | `DocxEditorTextFormFieldDialogComponent` | ported | Inputs `session`, `className`, `styles`, and `preset`. |
| `DocxEditorToolbar` | const | `DocxEditorToolbarComponent` | ported | `fieldset[docxEditorToolbar]`. The compound members are standalone parts (`docxToolbarButton`, `docxToolbarAction`, `docxToolbarSeparator`) and `ng-template` directives (`docxSlot`, `docxToolbarGroup`), see D3. |
| `DocxEditorToolbarGroupProps` | interface | `DocxToolbarGroupDirective` | ported | The props are the directive inputs. `class` is `className`, because an `ng-template` takes no class. |
| `DocxEditorToolbarNamespace` | interface |  | dropped | Dropped: Angular has no compound namespace object. Each toolbar part is a standalone component with its own selector (see the README table of toolbar parts), and `docxSlot` replaces a part in place. |
| `DocxEditorToolbarProps` | interface | `DocxEditorToolbarComponent` | ported | The props are the component inputs `preset`, `overflow`, and `t`. `onSave` ports with the save part. |
| `DocxEditorToolbarSlotProps` | interface | `DocxSlotDirective` | ported | `slotId`, `hidden`, and `overflowContent` are `docxSlot`, `docxSlotHidden`, and `docxSlotOverflow`. |
| `DocxEditorUnsupportedElement` | const | `DocxEditorUnsupportedElementDirective` | ported | `<ng-template docxEditorUnsupportedElement let-element>` inside `<docx-editor>` or a `docxEditorRoot`. The first declaration that registers wins: a declaration inside an `@if` registers after a static one. |
| `DocxEditorUnsupportedElementProps` | interface | `DocxEditorUnsupportedElementDirective` | ported | Inputs `match`, `layout`, and `includePartial`. The template context is `DocxUnsupportedElementContext`. A new `layout` object updates the rule; a mutation inside the same object does not. |
| `DocxEditorVerticalRuler` | const | `DocxEditorVerticalRulerComponent` | ported | `<docx-editor-vertical-ruler>`. It applies a margin change to the section at the caret as one undo step. |
| `DocxEditorViewport` | const | `DocxEditorViewportComponent` | ported |  |
| `DocxEditorViewportProps` | interface | `DocxEditorViewportComponent` | ported | Angular hosts set `class` and `style` on the host element. Children are content projection. |
| `DocxEditorWatermarkDialog` | const | `DocxEditorWatermarkDialogComponent`, `DocxEditorWatermarkPreviewComponent` | ported | `<docx-editor-watermark-dialog>`. `Preview` is the `preview` part and the `<docx-editor-watermark-preview>` component. The other compound parts are `docxDialogPart` templates and `docxDialogOutlet`. |
| `DocxEditorWatermarkDialogProps` | interface | `DocxEditorWatermarkDialogComponent` | ported | Input `presets`. Inputs `open` (default `true`), `closeHandler`, `className`, `styles`, and `preset`, and the `closed` output in the place of `onClose`. |
| `DocxEditorWindow` | const | `DocxEditorWindowComponent` | ported |  |
| `DocxEditorWindowProps` | interface | `DocxEditorWindowComponent`, `DocxEditorWindowStyles` | ported | `onClose` is the `close` output. `open` has two-way binding through `openChange`. |
| `DocxFontOrigin` | type | `DocxFontOrigin` | ported |  |
| `DocxFontsInput` | type | `DocxFontsInput` | ported |  |
| `DocxFontsSource` | type | `DocxFontsSource` | ported |  |
| `DocxSource` | type | `DocxSource` | ported |  |
| `DrawingGraphicKind` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `DrawingSupport` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `DrawingSupportIssue` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `Editor` | re-export from core | `Editor` | ported |  |
| `EditorCaret` | interface |  | dropped | Deferred: composition API, see task 12.1. |
| `EditorCommand` | re-export from core | `EditorCommand` | ported |  |
| `EditorCommandState` | interface | `EditorCommandState` | ported |  |
| `EditorFontError` | re-export from core | `EditorFontError` | ported |  |
| `EditorFontErrorCode` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `EditorMode` | type | `DocxEditorMode` | ported | The same union: `'edit' | 'view' | 'suggesting'`. |
| `EditorQuery` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `EditorScope` | re-export from core | `EditorScope` | ported |  |
| `EditorSnapshot` | re-export from core | `EditorSnapshot` | ported |  |
| `EditorValueCommandState` | interface | `EditorValueCommandState` | ported |  |
| `FontConfiguration` | re-export from core | `FontConfiguration` | ported |  |
| `FontConfigurationBase` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `FontConfigurationFragment` | re-export from core | `FontConfigurationFragment` | ported |  |
| `FontFaceRequest` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `FontFamilyItemProps` | interface |  | dropped | Dropped: the `Trigger`, `Content`, and `Item` compound parts with `asChild` are a Vue mechanism. An Angular host replaces the slot with `docxSlot` and builds its own picker on `injectFontFamily`. |
| `FontFamilyNamespace` | interface |  | dropped | Dropped: the `Trigger`, `Content`, and `Item` compound parts with `asChild` are a Vue mechanism. An Angular host replaces the slot with `docxSlot` and builds its own picker on `injectFontFamily`. |
| `FontFamilyPartProps` | interface |  | dropped | Dropped: the `Trigger`, `Content`, and `Item` compound parts with `asChild` are a Vue mechanism. An Angular host replaces the slot with `docxSlot` and builds its own picker on `injectFontFamily`. |
| `FontFamilyProps` | interface | `DocxToolbarFontFamilyComponent` | ported | `div[docxToolbarFontFamily]`. `hidden` is a `docxSlotHidden` template in the toolbar. |
| `FontLoadFailure` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `FontLoadFailureReason` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `FontOption` | interface |  | dropped | Dropped: only the deprecated Vue `ToolbarProps` uses it, and that interface has no row. |
| `FontOrigin` | re-export from core | `FontOrigin` | ported |  |
| `FontResolutionRequest` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `FontResolver` | re-export from core | `FontResolver` | ported |  |
| `FontResolverMark` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `FontsInput` | type | `FontOriginInput` | ported | Angular reads a signal origin with `isSignal`; every other function is a resolver. |
| `FontSource` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `FontSourceSubstitution` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `FontUrlSource` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `generateRulerTicks` | re-export from core | `generateRulerTicks` | ported |  |
| `GoToBookmarkProblem` | type | `GoToBookmarkProblem` | ported |  |
| `HeaderFooterState` | type | `HeaderFooterState` | ported | The core contract type, exported again. |
| `HIGHLIGHT_REFRESH_MS` | re-export from core | `HIGHLIGHT_REFRESH_MS` | ported |  |
| `HighlightHit` | re-export from core | `HighlightHit` | ported |  |
| `HighlightKind` | re-export from core | `HighlightKind` | ported |  |
| `HighlightOptions` | re-export from core | `HighlightOptions` | ported |  |
| `HighlightRange` | re-export from core | `HighlightRange` | ported |  |
| `HighlightRect` | re-export from core | `HighlightRect` | ported |  |
| `HighlightResult` | re-export from core | `HighlightResult` | ported |  |
| `HighlightSource` | re-export from core | `HighlightSource` | ported |  |
| `HorizontalRuler` | const | `DocxHorizontalRulerComponent` | ported | `<docx-horizontal-ruler>`, driven by its inputs alone. |
| `HorizontalRulerProps` | interface | `DocxHorizontalRulerComponent` | ported | Inputs `pageSetup`, `zoom`, `editable`, `showIndentHandles`, `indent`, `indentEditable`, `unit`, `className`, `styles` (Vue `style`), and `tabMarks` (`RulerTabStop`). The Vue callbacks are the outputs `leftMarginChange`, `rightMarginChange`, `marginDragEnd`, `indentChange`, `indentDragEnd`, and `tabMarkRemove`. The handles move when `indentEditable` is set; Angular cannot see whether a host listens to `indentChange`. |
| `HyperLinkActionProps` | interface | `DocxHyperlinkPartDirective` | ported | `icon` is the template content of the action part. |
| `HyperLinkPartProps` | interface | `DocxHyperlinkPartDirective` | ported | `className`, `asChild`, and `hidden` are inputs of the part template, and `children` is its content. Added: `styles`, `attributes`, `keepContent`. |
| `HyperlinkPopupAnchor` | interface | `HyperlinkPopupAnchor` | ported |  |
| `HyperlinkPopupMode` | type | `HyperlinkPopupMode` | ported |  |
| `HyperlinkPopupState` | interface | `HyperlinkPopupState` | ported |  |
| `HyperLinkProps` | interface | `DocxEditorHyperlinkComponent` | ported | `className`, `preset`, and `hidden` are inputs. Dropped: `asChild` on the panel, because the panel's class carries its position. |
| `ImageAltText` | const | `DocxToolbarImageAltTextComponent` | ported | `div[docxToolbarImageAltText]`. |
| `ImageInsertProvider` | const | `DocxImageInsert` | ported | The root provides the service. The content renders its file input and its refusal, and handles a pasted or dropped picture file. Vue `useImageInsert` and `useImageInsertOptional` are `inject(DocxImageInsert)` and `injectImageInsert()`. |
| `ImageInsertTrigger` | const | `DocxToolbarImageInsertComponent` | ported | `button[docxToolbarImageInsert]`. Insert > Image (`docx-menu-item` with `image.insert`) opens the same picker. |
| `ImagePropertiesTrigger` | const | `DocxToolbarImagePropertiesComponent` | ported | `button[docxToolbarImageProperties]`. |
| `ImagePropertiesTriggerProps` | interface | `DocxToolbarImagePropertiesComponent` | ported | Your content in the button replaces the icon. Vue `asChild` is a `docxSlot` template, and `hidden` is `docxSlotHidden`. |
| `ImageWrap` | const | `DocxToolbarImageWrapComponent` | ported | `div[docxToolbarImageWrap]`. |
| `ImageWrapTarget` | re-export from core | `ImageWrapTarget` | ported |  |
| `IndentUpdate` | interface | `IndentUpdate` | ported |  |
| `isFieldLink` | function | `isFieldLink` | ported |  |
| `isFontResolver` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `ListState` | interface |  | dropped | Dropped: only the deprecated Vue `SelectionFormatting` and `FormattingAction` use it, and they have no row. |
| `ListType` | type |  | dropped | Dropped: only the deprecated Vue `SelectionFormatting` and `FormattingAction` use it, and they have no row. |
| `loadFonts` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `LoadFontsRequest` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `LoadFontsResult` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `LOADING_SNAPSHOT` | re-export from core | `LOADING_SNAPSHOT` | ported |  |
| `LocaleProvider` | const | `DocxEditorI18nDirective`, `provideDocxEditorI18n` | ported |  |
| `LocaleProviderProps` | interface | `DocxEditorI18nDirective`, `DocxEditorI18nOptions` | ported | `i18n` is the `docxEditorI18n` input, `dir` is the `docxEditorDir` input. |
| `MarkedFontResolver` | re-export from core | `MarkedFontResolver` | ported |  |
| `MAX_RESOLVER_FAMILIES` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `MaybeRefOrGetter` | type |  | dropped | Vue-only mechanism: Angular `inject*` functions take an options function that reads signals. |
| `MenuActionProps` | interface | `DocxMenuItemComponent` | ported | `className` and `hidden` are inputs of `docx-menu-item`, which routes `file.open`, `file.save`, and the dialog slots to their handlers. |
| `MenuGroupProps` | interface | `DocxMenuGroupComponent` | ported | `div[docxMenuGroup]` with `label` and `labelKey`. A host hides it with `@if`. |
| `MenuId` | type | `DocxMenuComponent` | ported | The `menu` input is a string: a registry id or a host id. |
| `MenuItemBaseProps` | interface | `DocxMenuItemComponent` | ported | Inputs `labelKey`, `shortcutKey`, `className`, and `hidden`. |
| `MenuItemProps` | interface | `DocxMenuItemComponent` | ported | The `slotId` input. The deprecated `slot` prop has no Angular counterpart. |
| `MenuPartComponent` | interface |  | dropped | Dropped: Angular pins a menu with the `menu` input of `docx-menu`, not with a component per id. |
| `MenuProps` | interface | `DocxMenuComponent` | ported | Inputs `menu` (Vue `id`), `labelKey`, `label`, `icon` (Material Symbols paths), `className`, `hidden`, and `preset`. Row overrides are `docxSlot` templates. |
| `MenuReportIssueProps` | interface | `DocxEditorMenuComponent` | ported | The bar inputs `reportIssue` (`false` removes the row) and `reportIssueHandler` (Vue `onSelect`) replace the part. |
| `MenuReviewersProps` | type | `DocxMenuReviewersComponent` | ported | Inputs `className` and `hidden`. |
| `MenuRowProps` | interface | `DocxMenuRowComponent` | ported | `button[docxMenuRow]`: the attribute value is the `data-slot` marker, inputs `icon`, `shortcut`, `disabled`, `reason` (Vue `title`), `active`, `radio` (Vue `selected`), `rowClass`, and the `activate` output (Vue `onSelect`). An `[docxMenuRowIcon]` element replaces the icon. |
| `MenuSeparatorProps` | interface | `DocxMenuSeparatorComponent` | ported | `div[docxMenuSeparator]`; the host sets `class`. |
| `MenuSubmenuBaseProps` | interface | `DocxMenuSubmenuComponent` | ported | Inputs `paths` and `className`; the content is the panel. |
| `MenuSubmenuProps` | interface | `DocxMenuSubmenuComponent` | ported | Inputs `label` and `labelKey`. |
| `MenuTableGridProps` | interface |  | dropped | Dropped: the registry `table.insert` row renders the size grid itself. A host grid is the toolbar's `docx-table-size-grid`, which ports as a public part with task 8.1 if a host needs it. |
| `NavigateHighlightCommand` | re-export from core | `NavigateHighlightCommand` | ported |  |
| `NavigateToChangeOptions` | re-export from core | `NavigateToChangeOptions` | ported |  |
| `NAVIGATION_PANE_GAP` | const | `NAVIGATION_PANE_GAP` | ported |  |
| `NAVIGATION_PANE_INSET` | const | `NAVIGATION_PANE_INSET` | ported |  |
| `NAVIGATION_PANE_MIN_PAGE_ROOM` | const | `NAVIGATION_PANE_MIN_PAGE_ROOM` | ported |  |
| `NAVIGATION_PANE_WIDTH` | const | `NAVIGATION_PANE_WIDTH` | ported |  |
| `NavigationClose` | const | `DocxNavigationCloseComponent` | ported | `button[docxNavigationClose]`. Content replaces the arrow icon. |
| `NavigationFind` | const | `DocxNavigationFindComponent` | ported | `[docxNavigationFind]`, the Find tab panel. |
| `NavigationGoTo` | const | `DocxNavigationGoToComponent` | ported | `[docxNavigationGoTo]`, the Go to tab panel. |
| `NavigationHeader` | const | `DocxNavigationHeaderComponent` | ported | `[docxNavigationHeader]`. Content replaces the close arrow and the title. |
| `NavigationHeadings` | const | `DocxNavigationHeadingsComponent` | ported | `[docxNavigationHeadings]`, the Headings tab panel. |
| `navigationPaneOverlays` | function | `navigationPaneOverlays` | ported |  |
| `navigationPaneReservation` | function | `navigationPaneReservation` | ported |  |
| `NavigationPartProps` | interface |  | dropped | Dropped: each part is an attribute component on the element that it renders, so hosts set `class`, `style`, and other attributes on the element. Content replaces the default content. |
| `navigationShift` | function | `navigationShift` | ported |  |
| `NavigationShiftInput` | interface | `NavigationShiftInput` | ported |  |
| `NavigationTab` | const | `DocxNavigationTabComponent` | ported | `button[docxNavigationTab]`, with the tab as the attribute value: `<button docxNavigationTab="find">`. |
| `NavigationTabProps` | interface | `DocxNavigationTabComponent` | ported | `value` is the `docxNavigationTab` input. |
| `NavigationTabs` | const | `DocxNavigationTabsComponent` | ported | `[docxNavigationTabs]`. Content replaces the three tabs. |
| `NavigationTabValue` | type | `NavigationTab` | ported |  |
| `NavigationTitle` | const | `DocxNavigationTitleComponent` | ported | `[docxNavigationTitle]`. Content replaces the title. |
| `NavigationToggle` | const | `DocxNavigationToggleComponent` | ported | `button[docxNavigationToggle]`, the disc. Content replaces the icon. |
| `NormalizedImagePayload` | type | `NormalizedImagePayload` | ported |  |
| `normalizeImageBytes` | function | `normalizeImageBytes` | ported | `emuToPoints` and `pointsToEmu` are exported beside it. |
| `NotePropertiesState` | type | `NotePropertiesState` | ported |  |
| `OBJECT_SLOT_PARTS` | const | `OBJECT_SLOT_PARTS` | ported |  |
| `ObjectButtonPartProps` | interface | `ObjectButtonPartProps` | ported | Changed: `icon` takes SVG path data. Dropped: `asChild` and `children`, because an Angular host places its own control with `injectObjectControl`. |
| `ObjectControlProps` | interface | `ObjectControlProps` | ported | The inputs of every part. Hosts set `class` on the part element, which renders no box; `className` puts classes on the control. |
| `ObjectControlState` | interface | `ObjectControlState` | ported | Signals in place of computed refs. |
| `ObjectControlVariant` | type | `ObjectControlVariant` | ported |  |
| `ObjectPartComponent` | type | `ObjectPartComponent` | ported | A part class with a static `docxSlot`. |
| `ObjectSlotId` | type | `ObjectSlotId` | ported |  |
| `ObjectSlotReadValueMap` | re-export from core | `ObjectSlotReadValueMap` | ported |  |
| `ObjectSlotValueMap` | re-export from core | `ObjectSlotValueMap` | ported |  |
| `ObjectToggleControl` | interface | `ObjectToggleControl` | ported |  |
| `ObjectToggleSlotId` | re-export from core | `ObjectToggleSlotId` | ported |  |
| `OUTLINE_BUTTON_LEFT_OFFSET` | const | `OUTLINE_BUTTON_LEFT_OFFSET` | ported |  |
| `OUTLINE_BUTTON_RESERVED_SPACE` | const | `OUTLINE_BUTTON_RESERVED_SPACE` | ported |  |
| `OUTLINE_LEFT_OFFSET` | const | `OUTLINE_LEFT_OFFSET` | ported |  |
| `OUTLINE_RESERVED_SPACE` | const | `OUTLINE_RESERVED_SPACE` | ported |  |
| `OutlineHeading` | type | `OutlineHeading` | ported |  |
| `OutlineHeadingItem` | interface | `OutlineHeadingItem` | ported |  |
| `PageIndicator` | const |  | dropped | Dropped: the Vue packaged editor does not render it. The packaged page number is `DocxEditorPageNumberComponent`. |
| `PageIndicatorProps` | interface |  | dropped | Dropped: see `PageIndicator`. |
| `PageNumberTranslationContext` | const |  | dropped | Dropped: a Vue bridge from the packaged `t` prop. Angular reads the root's `translate` input, with the active catalog for a key that it does not answer. |
| `PageSetup` | re-export from core | `PageSetup` | ported |  |
| `PageSetupDialogFields` | interface | `PageSetupDialogFields` | ported |  |
| `PageSetupUpdate` | interface | `PageSetupUpdate` | ported |  |
| `PaginatedDocxEditor` | const |  | dropped | Deprecated shell: the proposal does not port `PaginatedDocxEditor`. `DocxEditorComponent` has the same inputs and methods. |
| `PaginatedDocxEditorExpose` | type |  | dropped | Deprecated shell: the proposal does not port `PaginatedDocxEditor`. `DocxEditorComponent` has the same inputs and methods. |
| `PaginatedDocxEditorHandle` | interface |  | dropped | Deprecated shell: the proposal does not port `PaginatedDocxEditor`. `DocxEditorComponent` has the same save, load, and command methods. |
| `PaginatedDocxEditorProps` | interface |  | dropped | Deprecated shell: the proposal does not port `PaginatedDocxEditor`. `DocxEditorComponent` has the same inputs and methods. |
| `PaginatedDocxEditorShellProps` | interface |  | dropped | Deprecated shell: the proposal does not port `PaginatedDocxEditor`. `DocxEditorComponent` has the same inputs and methods. |
| `PANE_SECTIONS` | re-export from core |  | dropped | Deferred: composition API, see task 12.1. |
| `PaneSection` | re-export from core | `PaneSection` | ported |  |
| `PaneSectionId` | re-export from core | `PaneSectionId` | ported |  |
| `PaneSectionIds` | re-export from core | `PaneSectionIds` | ported |  |
| `paneSections` | re-export from core |  | dropped | Deferred: composition API, see task 12.1. |
| `ParagraphAlignment` | type |  | dropped | Dropped: only the deprecated Vue `SelectionFormatting` and `FormattingAction` use it, and they have no row. |
| `ParagraphFlagState` | re-export from core | `ParagraphFlagState` | ported |  |
| `ParagraphFormatRead` | re-export from core | `ParagraphFormatRead` | ported |  |
| `ParagraphFormatUpdate` | re-export from core | `ParagraphFormatUpdate` | ported |  |
| `ParagraphsChangeEvent` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `ParagraphStyleItemProps` | interface |  | dropped | Dropped: the `Trigger`, `Content`, and `Item` compound parts with `asChild` are a Vue mechanism. An Angular host replaces the slot with `docxSlot` and builds its own picker on `injectParagraphStyle`. |
| `ParagraphStyleNamespace` | interface |  | dropped | Dropped: the `Trigger`, `Content`, and `Item` compound parts with `asChild` are a Vue mechanism. An Angular host replaces the slot with `docxSlot` and builds its own picker on `injectParagraphStyle`. |
| `ParagraphStyleOption` | interface | `ParagraphStyleOption` | ported |  |
| `ParagraphStylePartProps` | interface |  | dropped | Dropped: the `Trigger`, `Content`, and `Item` compound parts with `asChild` are a Vue mechanism. An Angular host replaces the slot with `docxSlot` and builds its own picker on `injectParagraphStyle`. |
| `ParagraphStyleProps` | interface | `DocxToolbarParagraphStyleComponent` | ported | `div[docxToolbarParagraphStyle]`. |
| `ParagraphTabStop` | re-export from core | `ParagraphTabStop` | ported |  |
| `ParagraphText` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `ParagraphTextProofing` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `ParagraphTextReadOptions` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `ParagraphTextSpan` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `provideDocxEditor` | function |  | dropped | Vue-only mechanism. In Angular, `docxEditorRoot` owns the engine, and a host reads it with `injectDocxEditor` or the directive's `context`. |
| `ProvideDocxEditorResult` | interface |  | dropped | Vue-only mechanism, see `provideDocxEditor`. |
| `PX_PER_CM` | re-export from core | `PX_PER_CM` | ported |  |
| `PX_PER_INCH` | re-export from core | `PX_PER_INCH` | ported |  |
| `RefreshChange` | re-export from core | `RefreshChange` | ported |  |
| `RefreshChangeInput` | re-export from core | `RefreshChangeInput` | ported |  |
| `RefreshFailureCode` | re-export from core | `RefreshFailureCode` | ported |  |
| `RefreshHighlightAnimation` | re-export from core | `RefreshHighlightAnimation` | ported |  |
| `RefreshHighlightOptions` | re-export from core | `RefreshHighlightOptions` | ported |  |
| `RefreshLocation` | re-export from core | `RefreshLocation` | ported |  |
| `RefreshRefusal` | re-export from core | `RefreshRefusal` | ported |  |
| `RefreshRefusalFields` | re-export from core | `RefreshRefusalFields` | ported |  |
| `RefreshRefusalReason` | re-export from core | `RefreshRefusalReason` | ported |  |
| `RefreshResult` | re-export from core | `RefreshResult` | ported |  |
| `RefreshSubmission` | re-export from core | `RefreshSubmission` | ported |  |
| `RefreshUpdate` | re-export from core | `RefreshUpdate` | ported |  |
| `RefreshUpdateMode` | re-export from core | `RefreshUpdateMode` | ported |  |
| `ReplaceAcceptedTextCommand` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `ReplaceDocumentErrorCode` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `ReplaceDocumentOutcome` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `ReplaceDocumentRefusal` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `ReplaceDocumentRefusalReason` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `ReplaceDocumentRequest` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `ResolvedColorMode` | type | `ResolvedColorMode` | ported |  |
| `ResolvedRevisionMarkup` | re-export from core | `ResolvedRevisionMarkup` | ported |  |
| `REVIEW_MARKERS_GUTTER` | const | `REVIEW_MARKERS_GUTTER` | ported | The reservation for the markers and the add-comment button, from core's `REVIEW_MARKERS_GUTTER_PX`. |
| `REVIEW_PANE_GUTTER` | const | `REVIEW_PANE_GUTTER` | ported | The full reservation for the card column and the page-edge gap. |
| `ReviewAuthorInfo` | re-export from core | `ReviewAuthorInfo` | ported |  |
| `ReviewDisplayMode` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `reviewGutter` | function | `reviewGutter` | ported | The same pure rule. `injectReviewGutter` gives the live reservation. |
| `ReviewGutter` | interface | `ReviewGutter` | ported |  |
| `ReviewGutterInput` | interface | `ReviewGutterInput` | ported |  |
| `ReviewRailContext` | const | `ReviewRailContext` | ported | An `InjectionToken` of a `Signal<ReviewRailRegistry>`. Each root provides it. Outside a root it gives a detached registry. |
| `ReviewRailRegistry` | interface | `ReviewRailRegistry` | ported | The same members. A release runs once. |
| `RevisionAuthorAssignments` | re-export from core | `RevisionAuthorAssignments` | ported |  |
| `RevisionAuthorStyle` | re-export from core | `RevisionAuthorStyle` | ported |  |
| `RevisionChangedLinesMark` | re-export from core | `RevisionChangedLinesMark` | ported |  |
| `RevisionDeletionMark` | re-export from core | `RevisionDeletionMark` | ported |  |
| `RevisionMarkupChromeHandlers` | re-export from core | `RevisionMarkupChromeHandlers` | ported |  |
| `RevisionMarkupColor` | re-export from core | `RevisionMarkupColor` | ported |  |
| `RevisionMarkupDialogSession` | re-export from core | `RevisionMarkupDialogSession` | ported |  |
| `RevisionMarkupMark` | re-export from core | `RevisionMarkupMark` | ported |  |
| `RevisionMarkupNamedColor` | re-export from core | `RevisionMarkupNamedColor` | ported |  |
| `RevisionMarkupOptions` | re-export from core | `RevisionMarkupOptions` | ported |  |
| `RevisionStyles` | re-export from core | `RevisionStyles` | ported |  |
| `RULER_WIDTH` | const | `RULER_WIDTH` | ported |  |
| `rulerPageBox` | re-export from core | `rulerPageBox` | ported |  |
| `RulerTick` | re-export from core | `RulerTick` | ported |  |
| `RulerUnit` | re-export from core | `RulerUnit` | ported |  |
| `runToolbarCommand` | re-export from core | `injectEditorCommand` | ported | `execute` runs `runToolbarCommand`. See `toolbarCommandState`. |
| `ScopedChromeAnchor` | interface |  | dropped | Deferred: composition API, see task 12.1. The packaged header and footer chrome uses the internal `injectScopedChromeAnchor`. |
| `ScopedChromeAnchorPlacement` | type |  | dropped | Deferred: composition API, see task 12.1. The packaged header and footer chrome uses the internal `injectScopedChromeAnchor`. |
| `ScrollToAnchorOptions` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `SEARCH_DEBOUNCE_MS` | re-export from core | `SEARCH_DEBOUNCE_MS` | ported |  |
| `SEARCH_HIGHLIGHT_PRIORITY` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `SEARCH_HIGHLIGHT_SET` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `SEARCH_MATCH_LIMIT` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `SelectedChartCommand` | re-export from core | `SelectedChartCommand` | ported |  |
| `SelectedChartState` | re-export from core | `SelectedChartState` | ported |  |
| `SelectedShapeCommand` | re-export from core | `SelectedShapeCommand` | ported |  |
| `SHAPE_OUTLINE_DASHES` | re-export from core |  | dropped | Deferred: composition API, see task 12.1. |
| `SHAPE_OUTLINE_WIDTHS` | re-export from core |  | dropped | Deferred: composition API, see task 12.1. |
| `ShapeColorPartProps` | type | `ShapeColorPartProps` | ported | `icon` takes SVG path data; no `asChild`. |
| `ShapeFillState` | re-export from core | `ShapeFillState` | ported |  |
| `ShapeFormatState` | re-export from core | `ShapeFormatState` | ported |  |
| `ShapeOutlineDash` | re-export from core | `ShapeOutlineDash` | ported |  |
| `ShapeOutlineState` | re-export from core | `ShapeOutlineState` | ported |  |
| `ShapePaneChange` | re-export from core | `ShapePaneChange` | ported |  |
| `ShapePartProps` | type | `ShapePartProps` | ported |  |
| `Slot` | const |  | dropped | Deferred: composition API, see task 12.1. Angular parts use `*docxPartSlot` with `asChild`, see the `slot-ref.test.ts` row. |
| `SlotProps` | interface |  | dropped | Deferred: composition API, see task 12.1. See `Slot`. |
| `SplitCellDialogFields` | interface | `SplitCellDialogFields` | ported |  |
| `TableAction` | type |  | dropped | Dropped: only the deprecated Vue `ToolbarProps` uses it, and that interface has no row. |
| `TableBorderColorNamespace` | interface | `DocxToolbarTableBorderColorComponent` | ported | `div[docxToolbarTableBorderColor]`. The swatch body is the toolbar hex color picker; the shared color picker compound ports with phase 8. |
| `TableBorderStyleNamespace` | interface | `DocxToolbarTableBorderStyleComponent` | ported | `div[docxToolbarTableBorderStyle]`. |
| `TableBorderTargetNamespace` | interface | `DocxToolbarTableBorderTargetComponent` | ported | `div[docxToolbarTableBorderTarget]`. |
| `TableBorderWidthNamespace` | interface | `DocxToolbarTableBorderWidthComponent` | ported | `div[docxToolbarTableBorderWidth]`. |
| `TableCellFillNamespace` | interface | `DocxToolbarTableCellFillComponent` | ported | `div[docxToolbarTableCellFill]`. |
| `TableChromeItemProps` | interface |  | dropped | Dropped: the `Trigger`, `Content`, `Item`, and `Main` compound parts with `asChild` are a Vue mechanism. An Angular host replaces a table slot with `docxSlot`. |
| `TableChromePartComponent` | interface |  | dropped | Dropped: the `Trigger`, `Content`, `Item`, and `Main` compound parts with `asChild` are a Vue mechanism. An Angular host replaces a table slot with `docxSlot`. |
| `TableChromePartProps` | interface |  | dropped | Dropped: the `Trigger`, `Content`, `Item`, and `Main` compound parts with `asChild` are a Vue mechanism. An Angular host replaces a table slot with `docxSlot`. |
| `TextFormFieldDialogFields` | interface | `TextFormFieldDialogFields` | ported |  |
| `TextMatch` | re-export from core | `TextMatch` | ported |  |
| `textOffsetFromAccepted` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `ToolbarActionProps` | interface | `DocxToolbarActionComponent` | ported | The `select` emit is the `select` output. |
| `ToolbarAlignmentComponent` | interface | `DocxToolbarAlignmentComponent` | ported | `div[docxToolbarAlignment]`. |
| `ToolbarButtonProps` | interface | `DocxToolbarButtonComponent` | ported | The slot id is the `docxToolbarButton` input. The deprecated `slot` prop has no Angular counterpart. Content in the button replaces the registry icon. |
| `ToolbarChartInsert` | const | `DocxToolbarChartInsertComponent` | ported | The same part. A toolbar arrangement with `insert.chart` renders it. |
| `toolbarCommandState` | re-export from core | `injectEditorCommand` | ported | Angular does not re-export engine functions, so the engine stays one peer copy. `injectEditorCommand` reads `toolbarCommandState`; a host can import it from `@docx-editor.dev/core/editor`. |
| `ToolbarCommandState` | re-export from core | `EditorCommandState` | ported | See `toolbarCommandState`. |
| `ToolbarContext` | const | `DOCX_TOOLBAR_PLACEMENT`, `injectToolbarLabel` | ported | The toolbar provides its label function and the panel placement through Angular DI. The context object itself is internal (`DocxToolbarState`). |
| `ToolbarContextValue` | interface |  | dropped | Dropped: the Vue context value has `t` and `onSave`. Angular reads `t` with `injectToolbarLabel`; the save part ports with its menu in phase 5. |
| `ToolbarImageProperties` | const | `DocxToolbarImagePropertiesComponent` | ported | The toolbar renders it in the image group, and as a whole row in the "⋯" panel. |
| `ToolbarPartComponent` | interface |  | dropped | Dropped: the `docxSlot` static marker is a Vue mechanism. Angular reads the slot from the `docxSlot` template directive and the part selector. |
| `ToolbarPartProps` | type | `DocxToolbarButtonComponent` | ported | The props of a named part are the inputs of `button[docxToolbarButton]`. `hidden` is a `docxSlotHidden` template, and `asChild` is the host's own element with the part selector. |
| `ToolbarReviewersProps` | type | `DocxToolbarReviewersComponent` | ported | Inputs `className` and `hidden`. Content replaces the icon, in place of the `icon` prop. |
| `ToolbarSeparatorProps` | interface | `DocxToolbarSeparatorComponent` | ported |  |
| `ToolbarSlotPartComponent` | interface |  | dropped | Dropped: the `docxSlot` static marker is a Vue mechanism. Angular reads the slot from the `docxSlot` template directive and the part selector. |
| `ToolbarSlotPartProps` | interface | `DocxSlotDirective` | ported | `hidden` is `docxSlotHidden`. `class` is the class of the part element. |
| `ToolbarTranslate` | type | `DocxToolbarTranslate` | ported |  |
| `TranslationKey` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |
| `UnsupportedElement` | re-export from core | `UnsupportedElement` | ported |  |
| `UnsupportedElementLayout` | re-export from core | `UnsupportedElementLayout` | ported |  |
| `UnsupportedElementRule` | re-export from core | `UnsupportedElementRule` | ported |  |
| `useBookmarkDialog` | function | `injectBookmarkDialog` | ported |  |
| `UseBookmarkDialogReturn` | interface | `BookmarkDialogState` | ported | The Vue computed refs are signals. |
| `useBookmarks` | function | `injectBookmarks` | ported |  |
| `UseBookmarksReturn` | interface | `BookmarksState` | ported | The Vue shallow refs are signals. |
| `useChromeDir` | function | `injectChromeDir` | ported |  |
| `useChromeTranslate` | function |  | dropped | Deferred: composition API, see task 12.1. |
| `useCommentDraftRequest` | function | `injectCommentDraftRequest` | ported | Call it in an injection context. The registration lasts while the calling component lives. |
| `useCompareDocumentsDialog` | function |  | dropped | Deferred: composition API, see task 12.1. |
| `UseCompareDocumentsDialogReturn` | interface |  | dropped | Deferred: composition API, see task 12.1. |
| `useContentControl` | function | `injectContentControl` | ported | The root provides one shared instance. |
| `useContentControlInstance` | function | `injectContentControl` | ported | Outside a root, `injectContentControl()` returns a chrome without an editor. |
| `UseContentControlResult` | interface | `ContentControlChrome` | ported | The refs are signals. |
| `useContentControlWidget` | function | `injectContentControlWidget` | ported |  |
| `UseContentControlWidgetResult` | interface | `ContentControlWidgetState` | ported | The refs are signals. |
| `useContextMenuAnchor` | function | `injectContextMenuAnchor` | ported |  |
| `useContextMenuHighlights` | function | `injectContextMenuHighlights` | ported |  |
| `useContextMenuTarget` | function | `injectContextMenuTarget` | ported |  |
| `UseDialogReturn` | interface | `DocxDialogState` | ported | Signals in the place of refs. `injectDialog()` reads it inside a dialog. |
| `useDocumentOutline` | function | `injectDocumentOutline` | ported | Returns signals. |
| `UseDocumentOutlineResult` | interface | `DocumentOutlineResult` | ported |  |
| `useDocumentSearch` | function | `injectDocumentSearch` | ported | Returns signals. The options are a function that can read signals. |
| `UseDocumentSearchOptions` | interface | `DocumentSearchInjectOptions` | ported |  |
| `UseDocumentSearchResult` | interface | `DocumentSearchResult` | ported |  |
| `useDocxEditor` | function | `injectDocxEditor` | ported |  |
| `useDocxSource` | function | `injectDocxSource` | ported |  |
| `UseDocxSourceOptions` | interface | `DocxSourceOptions` | ported |  |
| `UseDocxSourceResult` | interface | `DocxSourceState` | ported | The members are signals. |
| `useEditorCaret` | function |  | dropped | Deferred: composition API, see task 12.1. |
| `useEditorColorMode` | function | `injectEditorColorMode` | ported |  |
| `UseEditorColorModeReturn` | interface | `EditorColorModeState` | ported |  |
| `useEditorCommand` | function | `injectEditorCommand` | ported |  |
| `useEditorEvent` | function | `injectEditorEvent` | ported |  |
| `useEditorHostDocument` | function | `injectEditorHostDocument` | ported |  |
| `UseEditorHostDocumentReturn` | type | `injectEditorHostDocument` | ported | The function returns `Signal<Document | null>`. |
| `useEditorSnapshot` | function |  | dropped | Vue-only mechanism: a version counter that makes a Vue render read the engine again. Angular reads engine state with `injectEditorState` (D2). |
| `useEditorState` | function | `injectEditorState` | ported |  |
| `useEditorValueCommand` | function | `injectEditorValueCommand` | ported |  |
| `useFontFamily` | function | `injectFontFamily` | ported |  |
| `UseFontFamilyResult` | interface | `FontFamilyState` | ported |  |
| `useFonts` | function | `injectFonts` | ported | It needs no injection context. |
| `useGoToBookmark` | function | `injectGoToBookmark` | ported | Returns signals. The options are a function that can read signals. |
| `UseGoToBookmarkOptions` | interface | `GoToBookmarkOptions` | ported |  |
| `UseGoToBookmarkReturn` | interface | `GoToBookmarkState` | ported |  |
| `useHeaderFooterState` | function | `injectHeaderFooterState` | ported |  |
| `useHighlightAt` | function | `injectHighlightAt` | ported | Returns a signal. The set name can be a function that reads signals. |
| `useHighlights` | function | `injectHighlights` | ported | Returns a signal. A signal source acts as a Vue ref: a signal that holds an array applies again only after a refresh, and a signal that holds an editor function runs again after document changes. The name and options can be functions that read signals. |
| `UseHighlightsReturn` | interface | `HighlightsState` | ported |  |
| `useHistoryGroup` | function | `injectHistoryGroup` | ported |  |
| `UseHistoryGroupReturn` | interface | `HistoryGroupState` | ported |  |
| `useHyperlinkPopup` | function | `injectHyperlinkPopup` | ported | Inside a root, the caller counts as a view of the shared popup until Angular destroys it. |
| `useHyperlinkPopupInstance` | function | `injectHyperlinkPopupInstance` | ported |  |
| `UseHyperlinkPopupResult` | interface | `HyperlinkPopup` | ported | `state` is a signal. |
| `useNavigationPane` | function | `injectNavigationPane` | ported | The options are a function that can read signals. Vue `onOpenChange` and `onTabChange` are option callbacks with the same names. |
| `UseNavigationPaneOptions` | interface | `NavigationPaneInjectOptions` | ported |  |
| `UseNavigationPaneResult` | interface | `NavigationPaneState` | ported | The values are signals. |
| `useNavigationShift` | function |  | dropped | Deferred: composition API, see task 12.1. The viewport applies the shift, and `navigationShift` gives its geometry. |
| `useNotePropertiesState` | function | `injectNotePropertiesState` | ported |  |
| `useNoteScopeState` | function | `injectNoteScopeState` | ported | Also exports the type `NoteScope`. |
| `useObjectControl` | function | `injectObjectControl` | ported | Toggle slots also get `toggle`. |
| `UseObjectControlReturn` | type | `UseObjectControlReturn` | ported |  |
| `useOpenFailure` | function | `injectOpenFailure` | ported |  |
| `UseOpenFailureOptions` | interface | `OpenFailureOptions` | ported | `t` is a translator or a signal of one. |
| `UseOpenFailureReturn` | interface | `OpenFailureState` | ported | Signals in the place of computed refs. |
| `usePageSetup` | function | `injectPageSetup` | ported |  |
| `usePageSetupDialog` | function | `injectPageSetupDialog` | ported |  |
| `UsePageSetupDialogReturn` | interface | `DocxDialogState` | ported | `DocxDialogState<PageSetupDialogFields>`. |
| `UsePageSetupReturn` | interface | `PageSetupState` | ported | Signals in the place of computed refs. |
| `usePaneRequest` | function | `injectPaneRequest` | ported | The listener runs in the Angular zone. |
| `useParagraphDialog` | function | `injectParagraphDialog` | ported |  |
| `UseParagraphDialogReturn` | interface | `ParagraphDialogState` | ported | `mixed` is a signal. |
| `useParagraphFormat` | function | `injectParagraphFormat` | ported |  |
| `UseParagraphFormatReturn` | interface | `ParagraphFormatState` | ported | Signals in the place of computed refs. |
| `useParagraphIndent` | function | `injectParagraphIndent` | ported |  |
| `UseParagraphIndentReturn` | interface | `ParagraphIndentState` | ported |  |
| `useParagraphStyle` | function | `injectParagraphStyle` | ported |  |
| `UseParagraphStyleResult` | interface | `ParagraphStyleState` | ported |  |
| `useReviewAuthors` | function | `injectReviewAuthors` | ported | Returns `Signal<readonly ReviewAuthorInfo[]>`. The toolbar and menu reviewers menus read it. |
| `useReviewGutter` | function | `injectReviewGutter` | ported | A `Signal<ReviewGutter>`. The viewport, the navigation pane, and the rulers read it. |
| `useRevisionMarkupDialog` | function | `injectRevisionMarkupDialog` | ported |  |
| `UseRevisionMarkupDialogReturn` | interface | `RevisionMarkupDialogState` | ported | `DocxDialogState<ResolvedRevisionMarkup>` with a required `reset`. |
| `useScopeClassName` | function | `injectScopeClassName` | ported |  |
| `useScopedChromeAnchor` | function |  | dropped | Deferred: composition API, see task 12.1. The packaged header and footer chrome uses the internal `injectScopedChromeAnchor`. |
| `useSelectedChart` | function | `injectSelectedChart` | ported |  |
| `UseSelectedChartReturn` | interface | `SelectedChartSignals` | ported | Signals in place of computed refs. |
| `useSelectedShape` | function | `injectSelectedShape` | ported |  |
| `UseSelectedShapeReturn` | interface | `SelectedShapeSignals` | ported | Signals in place of computed refs. |
| `useSplitCellDialog` | function | `injectSplitCellDialog` | ported |  |
| `UseSplitCellDialogReturn` | interface | `SplitCellDialogState` | ported | `limits` is a signal. |
| `useTableBorderTargetLabel` | function | `injectTableBorderTargetLabel` | ported |  |
| `useTextFormFieldDialog` | function | `injectTextFormFieldDialog` | ported |  |
| `UseTextFormFieldDialogReturn` | interface | `DocxDialogState` | ported | `DocxDialogState<TextFormFieldDialogFields>`. |
| `useToolbarContext` | function | `injectToolbarLabel` | ported | The only public reading of the toolbar context is its label function. |
| `useToolbarLabel` | function | `injectToolbarLabel` | ported |  |
| `useToolbarLabelFor` | function | `injectToolbarLabel` | ported | A host that needs its own translation passes the toolbar `t` input. |
| `useTranslation` | function | `injectTranslation` | ported | Returns `DocxEditorTranslation`. |
| `useWatermark` | function | `injectWatermark` | ported |  |
| `useWatermarkDialog` | function | `injectWatermarkDialog` | ported |  |
| `UseWatermarkDialogReturn` | interface | `DocxDialogState` | ported | `DocxDialogState<WatermarkDialogFields>`. |
| `UseWatermarkReturn` | interface | `WatermarkCommandState` | ported | The name avoids the core type `WatermarkState`. |
| `useZoom` | function | `injectZoom` | ported |  |
| `UseZoomResult` | interface | `ZoomState` | ported |  |
| `VERSION` | const |  | dropped | Dropped: a host reads the version from `@docx-editor.dev/angular/package.json`, which ng-packagr exports. |
| `VerticalRuler` | const | `DocxVerticalRulerComponent` | ported | `<docx-vertical-ruler>`, driven by its inputs alone. |
| `VerticalRulerProps` | interface | `DocxVerticalRulerComponent` | ported | Inputs `pageSetup`, `zoom`, `editable`, `unit`, `className`, and `styles` (Vue `style`). The Vue callbacks are the outputs `topMarginChange`, `bottomMarginChange`, and `marginDragEnd`. |
| `Watermark` | re-export from core | `Watermark` | ported |  |
| `WatermarkDialogFieldName` | type | `WatermarkDialogFieldName` | ported |  |
| `WatermarkDialogFields` | interface | `WatermarkDialogFields` | ported |  |
| `WatermarkDialogKind` | type | `WatermarkDialogKind` | ported |  |
| `WatermarkDialogLayout` | type | `WatermarkDialogLayout` | ported |  |
| `WatermarkState` | re-export from core | `WatermarkState` | ported |  |
| `WORD_DEFAULT_FONT` | re-export from core |  | dropped | Dropped: `@docx-editor.dev/core` is a required peer, so a host imports it from the engine. `<docx-editor>` needs no Angular re-export. |

## Tests

87 rows.

| Vue test | Angular spec | Status | Notes |
| --- | --- | --- | --- |
| `packages/vue/test/bookmark-dialog.test.ts` | `packages/angular/src/lib/bookmark/bookmark-dialog.spec.ts` | ported | Keeps: the Insert menu opens the dialog, and Add bookmarks the selection and closes; the list sorts by name or location and shows hidden bookmarks on request; invalid names disable Add and say why, and an existing name explains the move; Delete removes the picked bookmark, and Go To selects one and keeps the dialog; Ctrl+Shift+F5 opens the dialog in the content mount, named for the bookmark at the caret; a `bookmark` registry component replaces the dialog, `false` disables the command and the menu row, and the command opens it; a name with copies says so, and Keep first removes them. Added: the focus goes back to the menu trigger; Enter adds; Cancel writes nothing; an entry that turns back on registers the dialog again. |
| `packages/vue/test/build-external.test.ts` | `scripts/__tests__/angular-package.test.ts` | ported | Keeps, as a manifest claim: ng-packagr keeps each package import external and allows only `tslib` as a regular dependency, so the bundle cannot carry the engine. Dropped: the fresh tsup build and the CommonJS load, because ng-packagr emits only ES modules. |
| `packages/vue/test/chrome-composition.test.ts` | `packages/angular/src/lib/toolbar/toolbar.spec.ts`, `packages/angular/src/lib/toolbar/toolbar-paragraph.spec.ts`, `packages/angular/src/lib/toolbar/toolbar-pickers.spec.ts`, `packages/angular/src/lib/toolbar/toolbar-table.spec.ts`, `packages/angular/src/lib/packaged-popups.spec.ts`, `packages/angular/src/lib/loading/loading.spec.ts`, `packages/angular/src/lib/header-footer/header-footer-chrome.spec.ts`, `packages/angular/src/lib/review/review-gutter.spec.ts`, `packages/angular/src/lib/navigation/navigation-pane-host.spec.ts`, `packages/angular/src/lib/content-control/content-control.spec.ts` | ported | Ported (task 4.1): the default bar follows the registry with slot ids; a hidden slot leaves the bar; a slot override keeps registry order and its class; `preset=false` renders only the composed content; Bold reflects live engine state; Escape closes the More panel before the header scope and the format painter; More closes when focus leaves. Ported (tasks 4.2 to 4.4): the contextual table chrome shows in a table only, collapses before the ordinary groups, leads the More panel, and its menu takes its own Escape; the line-spacing menu ticks the spacing in force, also one that no preset matches; a dropdown inside More takes the first Escape and the panel the second; Escape from a host input closes the editing-mode menu and keeps its default. Dropped: the deprecated `slot` prop of `Toolbar.Button`, which Angular never had. Ported (task 6.3): More stays open behind the paragraph dialog that it opened, and the focus comes back to the line spacing trigger. Ported (task 10.1a), in `packages/angular/src/lib/toolbar/toolbar.spec.ts`: a host composes the reviewers menu with its own icon. Ported (task 6.7), in `packages/angular/src/lib/packaged-popups.spec.ts`: `hyperlinkPopup` false omits the popup. Ported (task 10.6), in their own specs: the header and footer chrome stays hidden until a region opens; `navigationShift` matches the reservation geometry; the navigation disc shows on the closed pane; the content control button is disabled outside a control. The menu and context menu `hidden`, `preset=false`, override, and Start claims: the `menu-composition.test.ts` and `context-menu-start.test.ts` rows keep the packaged ones. The rest: Deferred: composition API, see task 12.1. Dropped: the `image.insert` static slot marker, a Vue mechanism. Ported (task 9.5a), in `packages/angular/src/lib/loading/loading.spec.ts`: a `docxLoadingScreen` template replaces the packaged screen; the font notice stays hidden without substitutions. |
| `packages/vue/test/chrome-popup-dismissal.test.ts` | `packages/angular/src/lib/chrome-popup-dismissal.spec.ts` | ported | Keeps: for the menu bar and the reviewers menu, an Escape from the pages closes the popup and stops there, and an Escape from a host input closes it and keeps its default; focus that moves to another control closes the menu bar and a picker, and the Escape then reaches that control; focus that moves into a host's modal dialog closes a picker. Added: the reviewers menu lists the authors, and the arrow keys and Home move between its rows. |
| `packages/vue/test/content-control-widget-parts.test.ts` | `packages/angular/src/lib/content-control/content-control-widget.spec.ts`, `packages/angular/src/lib/content-control/content-control.spec.ts` | ported | Ported (task 9.3): month paging keeps the focus and closing restores the opener; a date session renders the packaged calendar on the authored month; Today commits the current date and the arrow keys roam across a month edge; a checkbox session applies its toggle at once; a host intercepts a checkbox with its own content (`[preset]="false"`); parts take a class, `data-*`, `hidden`, and `asChild` and keep their wiring; a combo box takes free text and Enter; an empty gallery announces its state and takes the focus; picture reads are bounded and a failure resolves `false` with retry feedback. Added: the inspector opens from its toolbar button, shows the control at the caret, closes on Escape, and Remove unwraps the control. |
| `packages/vue/test/content-lock-policy-prop.test.ts` | `packages/angular/src/lib/live-inputs.spec.ts` | ported | Keeps: the root and `<docx-editor>` pass the policy, so bold over a locked control succeeds only with it and the text stays; an equal new object does not warn; a changed value is ignored and warns once. |
| `packages/vue/test/context-menu-add-comment.test.ts` | `packages/angular/src/lib/review/comment-draft-request.spec.ts` | ported | Keeps: the row shows only while a review rail is mounted; in viewing mode the row is disabled with the translated viewing hint. Dropped: the `slotId`, `slot`, and hidden override warnings (Deferred: composition API, see task 12.1.), and the deprecated `review.comments` id, which Angular never had. |
| `packages/vue/test/context-menu-chart.test.ts` | `packages/angular/src/lib/context-menu/context-menu.spec.ts` | ported |  |
| `packages/vue/test/context-menu-keyboard.test.ts` | `packages/angular/src/lib/context-menu/context-menu-keyboard.spec.ts` | ported | Keeps: a keyboard-opened menu opens below the caret and follows the caret; a right-click opens at the pointer and names its target; a row that stays mounted follows a keyboard reopen of an open menu; with no painted caret, the menu opens at the document corner. Changed: Angular creates the rows in `docx-context-menu-start` once with the menu, so the probe row reads each open from `injectContextMenuAnchor` and `injectContextMenuTarget`, and the spec counts its creations. |
| `packages/vue/test/context-menu-link.test.ts` | `packages/angular/src/lib/context-menu/context-menu-link.spec.ts`, `packages/angular/src/lib/hyperlink/link-row-chrome.spec.ts` | ported | Keeps (task 5.2): the row is enabled and opens the registered link UI; in viewing mode it is disabled with the engine reason; a `text.link` slot template replaces the row; on a link the row says Edit link. Keeps (task 6.2): on a link the row opens the edit fields with the address; Escape, Enter, and Cancel close the popup and give the focus back to the document, and Escape keeps the selection. Changed: jsdom cannot focus the pages, so the specs count the engine's `focus` calls. Added: an empty address refuses Apply with an alert, and a press outside closes the popup. |
| `packages/vue/test/context-menu-placement.test.ts` | `packages/angular/src/lib/context-menu/context-menu-placement.spec.ts` | ported |  |
| `packages/vue/test/context-menu-start.test.ts` | `packages/angular/src/lib/context-menu/context-menu-target.spec.ts` | ported | Angular has no fragments: the spec checks that each start moves up and that the host rows stay below. The menu adds one separator below all starts. |
| `packages/vue/test/context-menu-target.test.ts` | `packages/angular/src/lib/context-menu/context-menu-target.spec.ts`, `packages/angular/src/lib/hyperlink/link-row-chrome.spec.ts`, `packages/angular/src/lib/bookmark/bookmark-dialog.spec.ts` | ported | Ported (task 5.2): the pages, the canvas, painted text, a painted drop-down field, and the content mount open the menu; a form control beside the pages keeps the browser menu, its focus, and its selection; a right-click on the open menu keeps it in place. Ported (task 6.2), in `packages/angular/src/lib/hyperlink/link-row-chrome.spec.ts`: the link popup renders inside the content mount; a right-click in its address field, on the panel, or on its buttons keeps the browser menu, the focus, the draft, and the selection. Ported (task 6.4), in `packages/angular/src/lib/bookmark/bookmark-dialog.spec.ts`: a dialog opens in the content mount, and a right-click on its label or on the dialog keeps the browser menu. |
| `packages/vue/test/context-menu.test.ts` | `packages/angular/src/lib/context-menu/context-menu.spec.ts`, `packages/angular/src/lib/text-form-field/text-form-field-dialog.spec.ts` | ported | Ported (task 5.2): a right-click opens the panel at the pointer; engine changes keep the one listener; the default rows; Paste closes before the clipboard read settles; a refused read disables Paste with the reason; the form field row opens the field dialog; the table of contents rows and Remove. Added: the table rows, Insert row below, and Split cells. Ported (task 6.4), in `packages/angular/src/lib/text-form-field/text-form-field-dialog.spec.ts`: the field row opens the packaged options dialog, and Apply saves the field. Changed: in a root, the Split cells row shows without a handler and opens the root's dialog. Ported (task 10.1d): without a review rail there is no Add comment row. Added, in `packages/angular/src/lib/review/comment-draft-request.spec.ts`: with a rail, the row follows the link row, requests a draft, and closes the menu; in viewing mode it is disabled with the editing mode hint; a host draft alone shows no row. |
| `packages/vue/test/deferred-notifier.test.ts` | `packages/angular/src/lib/root-audit.spec.ts` | ported | All claims. |
| `packages/vue/test/dialog-customization.test.ts` | `packages/angular/src/lib/dialog/dialog-parts.spec.ts` | ported | Keeps, on a spec dialog with the Field Options session contract: a custom Apply keeps the field wiring and closes only after an accepted write; a refused write stays open with an alert, and an abort closes the dialog; host classes merge with the packaged classes, and `asChild` keeps the packaged classes off the host element; a part forwards host attributes but keeps its own wiring; replacement content keeps its markup, a live label, the element, and the wiring. Changed: a host's own `(click)` on its element runs beside the part's handler, because Angular adds listeners and cannot drop them; the attribute `onclick` does not apply. Dropped: the SFC `children` forwarding claim (Vue-only mechanism). Added: a hidden part, `keepContent`, a component in a part template that reads `injectDialog()`, `preset` false, and the native dialog's focus, Escape, and scope class. |
| `packages/vue/test/document-refresh-edit.test.ts` | `packages/angular/src/lib/review/compare-documents.spec.ts` | ported | All claims. Added: the root renders the packaged Compare documents dialog with the default author; Compare sends the draft, changes the document, and closes the dialog; a compare with no differences keeps the dialog open and says so; a refused compare shows the error; Cancel closes the dialog; a `false` popup entry renders nothing. |
| `packages/vue/test/editing-mode-author.test.ts` | `packages/angular/src/lib/construction-inputs.spec.ts`, `packages/angular/src/lib/toolbar/toolbar-pickers.spec.ts` | ported | Keeps: `<docx-editor mode='suggesting'>` with the review module waits for an author, then records typing as tracked changes by that author; the open editing mode menu tracks author arrival and removal without a mode change; keyboard travel skips Suggesting without an author. |
| `packages/vue/test/editor-accessibility.test.ts` | `packages/angular/src/lib/ruler/rulers.spec.ts`, `packages/angular/src/lib/packaged-audit.spec.ts` | ported | Ported (task 9.4b): the vertical margin keys commit bounded values and respect a disabled ruler; in a root, a top margin key applies one undo step, and its label follows the catalog. Since task 10.5: `<docx-editor>` gives the viewport the region role, its label, and a tab stop, labels the pages and the toolbar `fieldset`, moves the top margin by key with one undo step, and its labels follow an `i18n` change. |
| `packages/vue/test/editor-composition.test.ts` | `packages/angular/src/lib/review/author-style.spec.ts`, `packages/angular/src/lib/root.directive.spec.ts`, `packages/angular/src/lib/editor-state.spec.ts`, `packages/angular/src/lib/editor-command.spec.ts`, `packages/angular/src/lib/viewport-content.spec.ts`, `packages/angular/src/lib/live-inputs.spec.ts`, `packages/angular/src/lib/root-audit.spec.ts` | ported | Ported (task 10.1a): `docx-editor-author-style` and `docx-editor-color-by-change-type` color the tracked changes; `injectReviewAuthors` returns the live roster. Added: an input change applies to the same engine, removal gives the author ramp back, a declaration in the content of `<docx-editor>` applies, a declaration outside a root throws, and the roster follows a declared color. The lifecycle claims are in `root.directive.spec.ts`; the state slice, loading snapshot, and event lifetime claims in `editor-state.spec.ts`; the unwired slot and listener count claims in `editor-command.spec.ts`; the KeepAlive claim (content that leaves and comes back) in `viewport-content.spec.ts`; the new bytes and zoom claims in `live-inputs.spec.ts`. Since task 10.5: `injectDocxEditor` outside a root, the engine identity, and `paragraphsChange` in `root-audit.spec.ts`. Dropped: the `useEditorCaret` claim. Deferred: composition API, see task 12.1. |
| `packages/vue/test/engine-popup-renderers.test.ts` | `packages/angular/src/lib/popups/engine-popups.spec.ts`, `packages/angular/src/lib/text-form-field/text-form-field-dialog.spec.ts`, `packages/angular/src/lib/content-control/content-control-widget.spec.ts` | ported | Ported (task 6.1), with a spec widget renderer: value widget ownership for the native, custom, and manual cases; checkbox presses reach a renderer only through `contentControlCheckbox`; picture presses reach a renderer only through `contentControlPicture`. Added: a live `false` entry cancels the next session, and a removed entry gives the presses back to the engine. Ported (task 9.3), in `packages/angular/src/lib/content-control/content-control-widget.spec.ts`: the packaged widget's own UI (date normalization, focus cleanup, the dropdown list, the gallery). Ported (task 6.4), in `packages/angular/src/lib/text-form-field/text-form-field-dialog.spec.ts`: the invalid-field acknowledgement closes the modal before the engine restores the focus. |
| `packages/vue/test/equation-popup.test.ts` | `packages/angular/src/lib/equation/equation.spec.ts` | ported | Focus return counts `editor.focus` calls, because jsdom cannot focus the pages. |
| `packages/vue/test/export-popup.test.ts` | `packages/angular/src/lib/export/export-dialog.spec.ts` | ported | Keeps every claim, with and without `<docx-editor>`. Changed: the Vue callback popup is a registry entry with static inputs (`{ component, inputs }`). Added: File > Export without a converter in the packaged dialog. |
| `packages/vue/test/field-results-prop.test.ts` | `packages/angular/src/lib/live-inputs.spec.ts` | ported | Keeps: the root and `<docx-editor>` pass `fieldResults`; `'editable'` types inside the saved result, the default types after it. A later change is ignored and warns once. |
| `packages/vue/test/font-origins.test.ts` | `packages/angular/src/lib/fonts.spec.ts` | ported | Keeps: an eager loader holds the document until it settles; a failing loader releases it and warns; eager origins compose first-wins and one rejection keeps the others; an on-demand resolver releases the document at once behind one stable identity that reads the latest origins; one resolver makes a list on demand, and a loader in it gets no argument; `injectFonts` gives the request to marked and unmarked resolvers of every arity, composes resolvers, returns a marked resolver, reports a function that returns an origin, reads `computed` and signal origins again on each resolve. |
| `packages/vue/test/font-shaping-lifecycle.test.ts` | `packages/angular/src/lib/construction-inputs.spec.ts` | ported | Keeps: an equal new `fontShaping` keeps edits, selection, and undo; a changed `maxFontBytes` creates a new engine, and later equal values keep that one. |
| `packages/vue/test/fonts-prop.test.ts` | `packages/angular/src/lib/construction-inputs.spec.ts` | ported | Keeps: a new `fonts` value on the root and on `<docx-editor>` reaches the same engine and session through `setFonts`. |
| `packages/vue/test/form-field-i18n.test.ts` | `packages/angular/src/lib/i18n.spec.ts`, `packages/angular/src/lib/live-inputs.spec.ts`, `packages/angular/src/lib/text-form-field/text-form-field-dialog.spec.ts` | ported | Ported: engine form labels follow the catalog and an explicit `translate` without a new engine, on the root and on `<docx-editor>`. Ported (task 6.4), in `packages/angular/src/lib/text-form-field/text-form-field-dialog.spec.ts`: on the root and on `<docx-editor>`, with the catalog and with an explicit `translate`, the open field options dialog follows the labels and keeps its element, its input, and its focus. |
| `packages/vue/test/header-footer-chrome.test.ts` | `packages/angular/src/lib/header-footer/header-footer-chrome.spec.ts` | ported | Keeps: the bar is hidden until a header or footer opens; it shows the region at a placed, visible position; Options opens the menu with enabled page field rows; a press on the menu keeps it, and a canceled press on the pages closes it. Adds: Close leaves the region; a page field runs its command; the packaged editor shows the bar only with its chrome. |
| `packages/vue/test/highlights-background-layout.test.ts` | `packages/angular/src/lib/highlights/highlights-background-layout.spec.ts` | ported | Keeps the claim: `injectHighlights` counts its ranges again as background layout adds pages. |
| `packages/vue/test/host-window-chrome.test.ts` | `packages/angular/src/lib/host-window.spec.ts`, `packages/angular/src/lib/toolbar/toolbar-pickers.spec.ts` | ported | Keeps: the window panel renders in the pop-out while open and comes back on close; turning `open` off moves the panel back before the window closes; a picker in the pop-out closes on a press in its own window, not in the opener. |
| `packages/vue/test/hydration-renderer-slots.test.ts` | `packages/angular/src/lib/packaged-audit.spec.ts` | ported | Since task 10.5: the table toolbar keeps its menus after the selection leaves a table and returns, in `<docx-editor>`. Dropped: the development-build guard and the function-slot warnings, because they test the Vue hydration renderer, and Angular templates have no slot functions. |
| `packages/vue/test/hyperlink-as-child.test.ts` | `packages/angular/src/lib/hyperlink/hyperlink.spec.ts` | ported | Keeps, over a stub popup: `asChild` keeps the packaged class off the host element and the wiring on it, and `className` reaches it; `asChild` with no `className` leaves only the host's class; without `asChild` the packaged part keeps its class beside `className`. Added: `keepContent` keeps the packaged icon. |
| `packages/vue/test/image-authoring.test.ts` | `packages/angular/src/lib/images/image-insert.spec.ts` | ported | Keeps: a PNG gets the size of its physical resolution. Adds: a chosen PNG becomes a picture at the caret, and one undo removes it. |
| `packages/vue/test/image-decode-port-prop.test.ts` | `packages/angular/src/lib/construction-inputs.spec.ts` | ported | Keeps: the root and `<docx-editor>` decode the picture with the port and keep its bytes on save; a new port creates a new engine that uses it; destroying the editor aborts a running decode. |
| `packages/vue/test/image-insert-refusal.test.ts` | `packages/angular/src/lib/images/image-insert.spec.ts` | ported | Keeps: a refused file shows an editor `alertdialog`, never a browser alert, and Close closes it; an unreadable file shows a refusal and changes nothing; `imageInsertError` replaces the dialog, and `false` shows nothing. Adds: Insert > Image opens the file picker. |
| `packages/vue/test/image-overlay-history.test.ts` | `packages/angular/src/lib/images/image-parts.spec.ts` | ported | Keeps: Mod+Z on the focused overlay undoes an Alt+arrow resize and prevents the browser undo, and Mod+Shift+Z redoes it. Adds: the overlay names the picture and has eight handles. |
| `packages/vue/test/image-panel-rows.test.ts` | `packages/angular/src/lib/images/image-parts.spec.ts` | ported | Keeps: in the "⋯" panel, each picture part is a whole labeled row, insert is disabled while a picture is selected, and a click opens the wrap menu, the alt text popup, or the properties dialog; in the bar, the parts stay icon buttons; a selected picture collapsed into More shows enabled rows, and the wrap menu keeps More open. Adds: a wrap choice, an alt text, and a new size each commit through the engine in one undo step; an `imageProperties` entry of `false` opens nothing. |
| `packages/vue/test/lifecycle-regression.test.ts` | `packages/angular/src/lib/packaged-api.spec.ts`, `packages/angular/src/lib/fonts.spec.ts`, `packages/angular/src/lib/root.directive.spec.ts`, `packages/angular/src/lib/navigation/navigation-cleanup.spec.ts` | ported | Ported: `ready` fires after pages paint; the `'blank'` source opens without warnings; a new inline `translate` keeps the engine and undo; an unrelated render keeps the engine; `ready`, `change`, and `fontError` emit once; destroy releases the engine; `injectDocxSource` follows a byte signal and aborts a stale fetch; `injectFonts` reads the current origin. Dropped: the `provideDocxEditor` claims (Vue-only mechanism). The hyperlink popup state claim is in `packages/angular/src/lib/hyperlink/hyperlink.spec.ts` (task 6.2). Ported (task 10.6), in `packages/angular/src/lib/navigation/navigation-cleanup.spec.ts`: a new query cancels the previous search debounce, and a new pane measurement disconnects the previous `ResizeObserver`. |
| `packages/vue/test/link-row-chrome.test.ts` | `packages/angular/src/lib/hyperlink/link-row-chrome.spec.ts`, `packages/angular/src/lib/packaged-popups.spec.ts` | ported | Keeps: with the popup, the toolbar button and the context menu row are enabled; without a link UI, both are disabled with the engine reason and open nothing; a host's own link UI enables both and they open it, and its removal disables them again; a host part that calls `injectHyperlinkPopup()` keeps the controls working; a caret inside a word opens the popup with that word, and Apply links it. Changed: most specs compose the root with `<docx-editor-hyperlink>`. Since task 6.7, `packages/angular/src/lib/packaged-popups.spec.ts` checks the packaged `hyperlinkPopup` flag: on, both controls are enabled and the popup opens; off, both are disabled with the engine reason. |
| `packages/vue/test/live-props.test.ts` | `packages/angular/src/lib/live-inputs.spec.ts`, `packages/angular/src/lib/ruler/rulers.spec.ts`, `packages/angular/src/lib/packaged-navigation.spec.ts` | ported | Ported: author, mode, translate, and locale apply to the same engine; another input change does not restore the host mode; a catalog change and then `translate` reach the engine; an equal new `translate` publishes no selection change; `colorMode` applies. The `title` claim is in `packages/angular/src/lib/packaged-menus.spec.ts`. The `rulers` claim is in `packages/angular/src/lib/ruler/rulers.spec.ts` (task 9.6). The `navigation` claim is in `packages/angular/src/lib/packaged-navigation.spec.ts` (task 7.3). |
| `packages/vue/test/loading-continued.test.ts` | `packages/angular/src/lib/loading/loading.spec.ts` | ported | Ported: the overlay and the in-flow screen stay the same element while a large document arrives; a small document removes the overlay; an engine that is never attached does not keep the overlay up. The Angular root loads new bytes into the same engine with `load()`, so the Vue hold across a new engine has no counterpart. |
| `packages/vue/test/loading-indicator.test.ts` | `packages/angular/src/lib/loading/loading.spec.ts` | ported | Ported: a `docxLoadingIndicator` template replaces only the spinner; in `<docx-editor>`, it shows on the loading page, then below the laid-out pages, and leaves with the open; a file that cannot be opened ends the wait at once with its code; with `chrome` false, the template warns once in development. |
| `packages/vue/test/locked-control-navigation-prop.test.ts` | `packages/angular/src/lib/live-inputs.spec.ts` | ported | Keeps: the root and `<docx-editor>` pass the mode; `'atomic'` steps over the control, the default steps into it. A later change is ignored and warns once, only for a real change. |
| `packages/vue/test/menu-composition.test.ts` | `packages/angular/src/lib/menu/menu-bar.spec.ts` | ported | Keeps: the default bar renders every registry menu in order; a cancelled press on the pages closes the open menu; a host save handler runs from File > Save; a row override reaches the export submenu without a duplicate row; direct bar actions stay tabbable and follow command state; right-to-left bar arrows follow the visual order and the direction change. Changed: the Page Setup popup claims are in `packages/angular/src/lib/page-setup/page-setup-dialog.spec.ts` (task 6.3): File > Page setup opens the packaged dialog, a `pageSetup` registry component replaces it, and `false` opens nothing. Moved: the export dialog claims (missing converters, Markdown export dialog) are in `packages/angular/src/lib/export/export-dialog.spec.ts` (task 6.5). Added: keyboard open and Escape, engine state on rows, Insert > Table, Review > Markup options, host menus, and the "⋯" menu. |
| `packages/vue/test/menu-download-name.test.ts` | `packages/angular/src/lib/menu/download.spec.ts` | ported | Keeps: a long run of dots and spaces stays linear; device names with an extension and a padded suffix; truncation leaves no trailing dot or space. |
| `packages/vue/test/menu-opening.test.ts` | `packages/angular/src/lib/menu/menu-bar.spec.ts` | ported | Keeps: the bar closes and its triggers are disabled while the next document opens, and they come back after the open. |
| `packages/vue/test/merge-arrangement.test.ts` | `packages/angular/src/lib/toolbar/toolbar.spec.ts` | ported | The default order, a hidden slot, `[preset]="false"`, a slot outside the arrangement that renders after the groups, and a replacement in place are in `toolbar.spec.ts`. Dropped: the last override wins and the Fragment unwrap, because Angular has no vnode children to merge. Deferred: composition API, see task 12.1. |
| `packages/vue/test/navigation-goto.test.ts` | `packages/angular/src/lib/navigation/navigation-goto.spec.ts` | ported | Keeps all claims: Ctrl+G and `openGoTo` open the tab with the name box focused; `goToShortcut: false` leaves the chord; the list sorts by name with numbers in order and shows hidden bookmarks on request; typing filters, the arrows move, and Enter jumps and gives focus to the document; an unknown name shows a message and moves nothing; the list follows the document; a read-only document jumps; the highlight follows its bookmark, and Home and End jump; Enter with nothing typed asks for a name; Escape clears, then closes; the list count, the match marks, and the groups by place; a host Go To UI with its shortcut off keeps Ctrl+G; a document without bookmarks explains how to add one. jsdom cannot focus the pages, so the spec counts calls to `editor.focus`. |
| `packages/vue/test/navigation-heading-page-break.test.ts` | `packages/angular/src/lib/navigation/navigation-heading-page-break.spec.ts` | ported | Keeps all claims: a heading click in the navigation pane or in the document outline puts the caret at the heading text, after a leading page break, and keeps offset 0 for a heading without a break. |
| `packages/vue/test/navigation-pane-host.test.ts` | `packages/angular/src/lib/navigation/navigation-pane-host.spec.ts`, `packages/angular/src/lib/packaged-navigation.spec.ts` | ported | Ported (task 7.1): the sticky pane in the scroll container; Ctrl/Cmd+F opens, refocuses, takes only the platform modifier, drops a declined request, drives a controlled pane, stays in its editor, and follows `findShortcut`; the disc label on macOS in Portuguese and at runtime; focus into Headings and back to the disc, Escape back to the opener, a removed pane, and the pages without scrolling (counted through `editor.focus`); narrow viewports, the review rail padding, inert page content, and a press on the page; the root `translate` and the pane `t`; the widest page; an open toolbar popup; and the inert focus target rules. Task 7.3: Ctrl+F opens Find in the packaged editor from the pages and from the toolbar. |
| `packages/vue/test/notes-context-menu.test.ts` | `packages/angular/src/lib/notes/notes-chrome.spec.ts` | ported | Keeps: a right-click in the open note opens the document menu only; a right-click on another note or on a reference mark opens the note menu only, visible to assistive technology; the menu closes on a press outside, Escape, and a scroll; the menu is a styled list that the keyboard operates and that closes when it opens the dialog. Adds: the menu deletes a note; a reference mark click opens the note bar, and Close leaves it; the dialog applies the numbering and closes on Escape; a `false` entry leaves the press to the document menu. |
| `packages/vue/test/open-failure-part.test.ts` | `packages/angular/src/lib/open-failure/open-failure.spec.ts` | ported | Ported (task 9.5b): nothing for a document that opens; the generic message and the stable code in an `alertdialog`; Close hides it and emits `dismiss`, and a later refusal of the same bytes shows it again; the actions template adds host buttons and a link with `docxOpenFailureAction` before an outlined Close; the content template replaces the packaged content; the message describes the alert, and a backdrop click does not close it; an actions template that renders nothing leaves Close primary; `<docx-editor>` mounts the dialog with and without chrome; a stale dismiss does not hide a newer refusal; a crashed open shows the dialog; `injectOpenFailure` feeds a host toast, also with a signal translator. Ported (task 9.6): `<docx-editor>` passes an `openFailure` object through and a `docxOpenFailureActions` template adds buttons; `openFailure` `false` removes the dialog, and the `openFailure` output still emits. Dropped: the `DocxEditor.OpenFailure` namespace static, because Angular has no component namespace. |
| `packages/vue/test/package-dependencies.test.ts` | `scripts/__tests__/angular-package.test.ts` | ported | All claims. |
| `packages/vue/test/package-exports.test.ts` | `scripts/__tests__/angular-package.test.ts` | ported | Keeps: the `styles.css` export resolves to a packed file that imports the engine stylesheet. Dropped: the `import` and `require` conditions, because ng-packagr writes the `.` export at build time and emits only ES modules. |
| `packages/vue/test/package-version.test.ts` |  | dropped | Dropped: Angular has no `VERSION` export, see the `VERSION` row. |
| `packages/vue/test/page-number-opening.test.ts` | `packages/angular/src/lib/page-number/page-number.spec.ts` | ported | Ported (task 9.4a): no count shows while a document opens; a counter shows the final page total once the last page is laid out. |
| `packages/vue/test/page-number.test.ts` | `packages/angular/src/lib/page-number/page-number.spec.ts` | ported | Ported (task 9.4a): beside or inside the viewport, the readout stays outside the scroll container, scopes itself, and shows the page on scroll; it does not scope itself again under a scoped wrapper; the packaged editor renders it in the workspace row under one scope. The claim about a viewport that is not mounted yet is covered: inside the viewport, nothing renders until the viewport's parent is known. Added: the readout fades after 600 ms, leaves with its part, and reads the root's `translate` input. |
| `packages/vue/test/paginated-form-save.test.ts` | `packages/angular/src/lib/packaged-api.spec.ts` | ported | Keeps: `save()` refuses (`invalidArgs`) a form field value that its format does not accept, and saves the value again after undo. The Angular spec uses `<docx-editor>`, because `PaginatedDocxEditor` is not ported. |
| `packages/vue/test/paragraph-dialog.test.ts` | `packages/angular/src/lib/paragraph/paragraph-dialog.spec.ts`, `packages/angular/src/lib/toolbar/toolbar-paragraph.spec.ts` | ported | Keeps: the line spacing menu opens the dialog (a click test in the place of the source read); the dialog seeds every field from the selection; a mixed flag is indeterminate and survives OK; it opens focused, and Escape closes it; every mixed field can be resolved, and a mixed line spacing locks At until a rule is picked; only a changed field is written; an asChild Apply keeps the command and the packaged fields; a custom layout keeps Apply, places a packaged field (`docxDialogOutlet` for `Field`), and sets a value through `injectParagraphDialog`; a custom layout reads and sets the direction; a draft cannot apply to a replacement document; the direction field seeds and writes, opens blank when mixed, and stays mixed if untouched. |
| `packages/vue/test/paragraph-hooks-lock-state.test.ts` | `packages/angular/src/lib/paragraph/paragraph-format.spec.ts` | ported | Ported (tasks 6.3 and 9.4c): `injectParagraphIndent().isEnabled` and `injectParagraphFormat().isEnabled` follow the caret out of and back into a content lock, a data binding, and both, and viewing mode takes them away. |
| `packages/vue/test/paragraph-style-labels.test.ts` | `packages/angular/src/lib/toolbar/toolbar-pickers.spec.ts` | ported | Keeps: built-in styles take the catalog label (also a localized style id such as `Ttulo1`), and the document's own styles keep their name. |
| `packages/vue/test/popup-config.test.ts` | `packages/angular/src/lib/popups/popup-config.spec.ts`, `packages/angular/src/lib/packaged-popups.spec.ts`, `packages/angular/src/lib/notes/notes-chrome.spec.ts` | ported | Ported (task 6.1): the root hosts only configured popups, inside the content, and honors live `false` entries; components keep their state across new registry objects and stay with their editor; a new session resets a draft, and a new entry object with the same component keeps it. Added: static inputs of an entry, and `DOCX_EDITOR_POPUPS` under the root's entries. Ported (task 6.7), in `packages/angular/src/lib/packaged-popups.spec.ts`: explicit entries, also `false`, win over the `hyperlinkPopup` flag; the packaged editor mounts a configured hyperlink once, inside the content; a `contextMenu` entry replaces the packaged menu without its options and reads the editor catalog with `injectTranslation()`. Ported (task 9.2), in `packages/angular/src/lib/notes/notes-chrome.spec.ts`: note popup callbacks stay within the editor that receives the gesture. |
| `packages/vue/test/print-popup.test.ts` | `packages/angular/src/lib/print/print-dialog.spec.ts` | ported | Keeps every claim, with and without `<docx-editor>` where the Vue test runs both. Dropped: the server render of the menu, a Vue server renderer claim, and `DocxEditorMenu.Print.docxSlot`, a Vue static part. Changed: unmounting is `fixture.destroy()`. |
| `packages/vue/test/props-primitives.test.ts` | `packages/angular/src/lib/ruler/rulers.spec.ts`, `packages/angular/src/lib/navigation/document-outline.spec.ts`, `packages/angular/src/lib/page-number/page-number.spec.ts` | ported | Ported (tasks 9.4b and 9.4c): `RULER_WIDTH`, the vertical ruler, and the horizontal ruler from their inputs alone. Added: the horizontal indent keys snap and respect a read-only ruler; a margin drag emits bounded margins and ends once; a tab double click removes the stop; in a root, an indent key and a margin drag each apply one undo step. The outline renders headings from its inputs in `document-outline.spec.ts`, and the page counter reads its label from the translations in `page-number.spec.ts`. Dropped: the `PaginatedDocxEditor` claim, because the proposal does not port the deprecated shell. |
| `packages/vue/test/review-gutter.test.ts` | `packages/angular/src/lib/review/review-gutter.spec.ts` | ported | All claims. |
| `packages/vue/test/review-overflow-navigation.test.ts` | `packages/angular/src/lib/review/review-overflow-navigation.spec.ts` | ported | All claims. |
| `packages/vue/test/revision-markup.test.ts` | `packages/angular/src/lib/review/revision-markup.spec.ts`, `packages/angular/src/lib/review/review-inputs.spec.ts` | ported | All claims. Since task 10.4: the `revisionMarkup` and `reviewDisplayMode` inputs of `<docx-editor>`, and a later `reviewDisplayMode` change warns once. Added: without the input the engine keeps its own settings; a declaration outside a root applies nothing; the root renders the packaged Track changes options dialog, OK applies the draft, Cancel drops it, Reset restores the defaults in the draft only, and a color picker sets a draft color. |
| `packages/vue/test/root-color-mode.test.ts` | `packages/angular/src/lib/color-mode.spec.ts`, `packages/angular/src/lib/host-window.spec.ts` | ported | Keeps: 'dark' puts `.dark` beside `.docx-editor`; omitted and 'light' stay light; a change applies without new elements; 'system' follows the OS setting and stops when it leaves 'system'; the pop-out follows the root; `injectEditorColorMode` and `injectScopeClassName` report the theme. The toolbar and menu bar check their own scope classes in tasks 4.1 and 5.1. |
| `packages/vue/test/runtime-audit.test.ts` | `packages/angular/src/lib/packaged-audit.spec.ts`, `packages/angular/src/lib/viewport-content.spec.ts`, `packages/angular/src/lib/toolbar/toolbar.spec.ts`, `packages/angular/src/lib/navigation/navigation-pane-host.spec.ts`, `packages/angular/src/lib/navigation/document-outline.spec.ts`, `packages/angular/src/lib/fonts.spec.ts`, `packages/angular/src/lib/notes/notes-chrome.spec.ts` | ported | Since task 10.5: an image paste and an image drag over a page in `packaged-audit.spec.ts`. The load-bearing viewport and content classes are in `viewport-content.spec.ts`, and a slot class merges in `toolbar.spec.ts`. The controlled pane and the find focus claims are in `navigation-pane-host.spec.ts` and `document-outline.spec.ts`; the source clearing claims in `fonts.spec.ts`; the per-editor note scope in `notes-chrome.spec.ts`. The toolbar labels follow a catalog change in `packaged-audit.spec.ts`. Dropped: `mergeHostClass`, because Angular merges a host `class` itself; the live `onSave` of the toolbar, because Angular saves through `saveHandler` of `[menu]` (`menu/menu-bar.spec.ts`); and `useStableDocxId`, because it guards the Vue SSR hydration only. |
| `packages/vue/test/scope-dispose.test.ts` | `packages/angular/src/lib/color-mode.spec.ts` | ported | Keeps: mounting the composed editor logs no warning and no error. |
| `packages/vue/test/scoped-chrome-anchor.test.ts` | `packages/angular/src/lib/root-audit.spec.ts` | ported | All claims, through `injectScopedChromeAnchor`. |
| `packages/vue/test/security.test.ts` | `packages/angular/src/lib/hyperlink/hyperlink.spec.ts`, `scripts/__tests__/angular-package.test.ts` | ported | Ported (task 6.2): `sanitizeHref` refuses `javascript:` targets; the popup shows a `javascript:` link as inert, with no Copy action, and following it opens nothing. Added: an `http` link is a button that opens its address. Ported (task 10.6), in `scripts/__tests__/angular-package.test.ts`: the Angular sources bind no `[innerHTML]` or `[outerHTML]` and call no `bypassSecurityTrust*`, the Angular form of the `v-html` scan. |
| `packages/vue/test/selection-range-state.test.ts` | `packages/angular/src/lib/root-audit.spec.ts` | ported | All claims. |
| `packages/vue/test/slot-ref.test.ts` |  | dropped | The Vue `Slot` forwards component refs and vnode props to one child. Angular parts use `*docxPartSlot` with `asChild`, which has no component ref. Deferred: composition API, see task 12.1. |
| `packages/vue/test/sugar-host.test.ts` | `packages/angular/src/lib/packaged-api.spec.ts`, `packages/angular/src/lib/loading/loading.spec.ts`, `packages/angular/src/lib/ruler/rulers.spec.ts`, `packages/angular/src/lib/packaged-menus.spec.ts`, `packages/angular/src/lib/packaged-navigation.spec.ts` | ported | Ported: `ready` emits once and the methods exist; `change` and `fontError` emit. Not kept: a new `document` value keeps the engine and calls `load()`, which the Angular browser test checks. The menu, title, save, open, context menu, and chrome band claims are in `packages/angular/src/lib/packaged-menus.spec.ts`. Ported (task 9.5a), in `packages/angular/src/lib/loading/loading.spec.ts`: the overlay loading page shows while no document is available, with a disabled toolbar; it stays up while a large document opens; the overlay mounts outside a root with the spinner and its label. Ported (task 9.6), in `packages/angular/src/lib/ruler/rulers.spec.ts`: the rulers clamp with the page on a narrow viewport. The navigation claims are in `packages/angular/src/lib/packaged-navigation.spec.ts` (task 7.3). |
| `packages/vue/test/text-highlights.test.ts` | `packages/angular/src/lib/highlights/text-highlights.spec.ts` | ported | Keeps all claims: a search marks every match, follows navigation, and clears for each highlight mode; the navigation pane marks matches only while the Find tab is open; a search from code shows in the open pane, and the pane drives it back; `injectHighlights` applies a signal of ranges, reports the counts, passes the proofing kind, and clears with its injection context; a function source runs again after document changes, a fixed array does not, and a signal that holds an editor function does; stale matches are checked against their text; `injectHighlightAt` reports the mark under the pointer; `refresh` runs the source again with a stable identity, applies an array again, and does nothing after destroy; an edit and a refresh run the source once; context menu rows read the marks under a right-click and at the caret for a keyboard open. jsdom has no `PointerEvent`, so the spec sends a `MouseEvent` named `pointermove`. |
| `packages/vue/test/toolbar-dev-warnings.test.ts` | `packages/angular/src/lib/toolbar/toolbar-pickers.spec.ts` | ported | Keeps: a development warning prints once. Dropped: the Vite and Node build signals. Angular decides development mode with `isDevMode()`, which the Angular build sets. |
| `packages/vue/test/toolbar-direction.test.ts` | `packages/angular/src/lib/i18n.spec.ts`, `packages/angular/src/lib/live-inputs.spec.ts`, `packages/angular/src/lib/toolbar/toolbar-link-direction.spec.ts` | ported | Keeps: the provider `dir` wins over the catalog; a right-to-left catalog mirrors the composed parts; a left-to-right catalog leaves the host direction; the packaged editor mirrors for Arabic and Hebrew and not for Portuguese; Right-to-left writes `w:bidi` and reads back pressed; the pressed state follows the caret; the default toolbar omits the direction buttons for a left-to-right language and shows them after alignment for a right-to-left one. |
| `packages/vue/test/toolbar-host-groups.test.ts` | `packages/angular/src/lib/toolbar/toolbar.spec.ts`, `packages/angular/src/lib/toolbar/toolbar-table.spec.ts` | ported | Ported (task 4.1): controls leave one at a time from the end of a group and More holds exactly those; a host group is measured, collapses, and shows its actions as panel rows; `after`, built-in ids, hidden groups, and all-hidden groups; label, labelKey, and id headings; `className` in the preset and alone; slot replacement in place with its panel content; a content-sized bar gets its groups back; the panel clamp, also right-to-left; `overflowContent` on a built-in group; the anchor, slot id, built-in setting, and reserved id warnings. Not kept: the template-style empty `hidden` attribute, which `booleanAttribute` covers. Ported (task 4.4): the table part opens a size grid and inserts the picked size; a second trigger click closes the grid and focuses the document; focus that leaves the grid closes it; the grid moves left to stay in the viewport; in More, Escape closes the grid and an insert closes the panel. Ported (task 5.1), in `packages/angular/src/lib/menu/menu-bar.spec.ts`: menus that do not fit move into one "⋯" menu, from the end. Deferred: composition API, see task 12.1. Menu bar host children stay once, are measured, and the "⋯" panel is clamped. Not kept: the two `Toolbar.AddComment` claims. The packaged toolbar does not show `review.addComment`, and a host-placed part is the composition API (Deferred: composition API, see task 12.1). A host button over the slot requests a draft in `packages/angular/src/lib/review/comment-draft-request.spec.ts`. |
| `packages/vue/test/toolbar-link-platform.test.ts` | `packages/angular/src/lib/toolbar/toolbar-link-direction.spec.ts` | ported | Keeps: the link control names the Mac modifier like the other buttons, keeps Ctrl on Windows, and normalizes a host translation; it sends the link request to the registered link UI, and without one it is disabled with the engine reason. Dropped: the server-render hydration claim. Angular hydration applies attribute bindings again on the client, so a label that differs between the server and a Mac client cannot cause a mismatch. |
| `packages/vue/test/toolbar-picker-accessibility.test.ts` | `packages/angular/src/lib/toolbar/toolbar-pickers.spec.ts`, `packages/angular/src/lib/toolbar/toolbar-paragraph.spec.ts` | ported | Keeps: the font family, style, and zoom pickers support arrows, Escape, and focus return; the font size input names its open list; the color popups are dialogs that give the focus back on Escape and to the pages after a pick; Escape closes a click-opened picker and stops there, and a host field keeps its Escape; Escape closes a picker before the header scope and the format painter; a canceled press on the pages closes each of the six popups, and a press inside keeps it. |
| `packages/vue/test/unsupported-elements.test.ts` | `packages/angular/src/lib/unsupported/unsupported-element.spec.ts` | ported | Ported (task 9.5c): custom content keeps the host's injection context and its clicks, and cleans up on repaint, on empty content, and on destroy; `<docx-editor>` customizes the sample chart; a declaration updates in place and gives the fallback back when its content is empty or when it leaves; a root declaration gives the fallback back for comment-only content; the first match wins and keeps its priority on updates; a new layout updates the rule, and a destroyed declaration removes it; one alternative-content drawing is one occurrence; rendered drawing previews opt in with `includePartial` and give the native graphic back. Changed: the custom-content claim runs on a painted chart through `docxEditorUnsupportedElement`, not on a fake occurrence through the internal `UnsupportedElements`, which Angular does not have, and it counts destroyed controls, not repaints. Dropped: the reactive `layout` object mutation, because Angular inputs change by reference. |
| `packages/vue/test/use-comment-draft-request.test.ts` | `packages/angular/src/lib/review/comment-draft-request.spec.ts` | ported | All claims. |
| `packages/vue/test/use-editor-command.test.ts` | `packages/angular/src/lib/editor-command.spec.ts` | ported | Keeps: state follows a payload change with the same type; `execute` returns false on a refusal; many commands share the root listeners; custom equality stops slice updates; a burst collapses through the deferred notifier; outside a root the command is disabled; range binding groups keyboard repeats and cleans up; a held stepper starts before its own keydown handler. |
| `packages/vue/test/viewport-rail.test.ts` | `packages/angular/src/lib/review/review-rail.spec.ts`, `packages/angular/src/lib/ruler/rulers.spec.ts` | ported | All claims. The ruler claim ported in task 9.4b. Added: a closed pane reserves the mirrored strip, and the ruler frame narrows with the gutter; a host `dir="rtl"` puts the column at the left; outside a root the registry serves no request. |
| `packages/vue/test/watermark-dialog.test.ts` | `packages/angular/src/lib/watermark/watermark-dialog.spec.ts` | ported | Keeps: Insert > Watermark opens the dialog, and Apply sets a text watermark in one undo step; it seeds from the existing watermark, and No watermark removes it; Cancel writes nothing; a chosen picture applies as a picture watermark, and the preview follows Auto and a scale; custom presets fill the preset select, and typed text shows Custom; the preview draws the draft and follows every field; Select picture works for any kind and switches to Picture; the first focus lands on the checked kind; an unchanged Apply writes nothing; No watermark on a document without one is no change; a custom layout places the preview part, which follows the draft. Changed: the spec stubs object URLs and `File.arrayBuffer`, which jsdom lacks. Dropped: the `Body` part with children, because an Angular host writes its own layout element. |
