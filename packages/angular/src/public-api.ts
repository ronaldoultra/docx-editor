/*
 * Public API of @docx-editor.dev/angular.
 */
export {
  DocxEditorComponent,
  type DocxEditorContextMenuOptions,
  type DocxEditorDocument,
  type DocxEditorMenuOptions,
  type DocxEditorMode,
  type DocxEditorNavigationOptions,
  type DocxEditorOpenFailureOptions,
} from './lib/docx-editor.component';
export {
  DOCX_REPORT_FILLER,
  defaultDocxReportFiller,
  provideDocxReportFiller,
  type DocxReportFillRequest,
  type DocxReportFiller,
  type DocxReportOptions,
} from './lib/report/report-filler';
export type { DocxReportFailure, DocxReportFilledEvent } from './lib/report/report-fill';
export type { DocxOpenFailure, DocxReportOpenFailure } from './lib/report/report-open-failure';
export {
  DocxReportDesignerComponent,
  type DocxReportDesignerTemplate,
} from './lib/report-designer/report-designer.component';
export type { DocxReportDesignerView } from './lib/report-designer/report-designer-preview';
export type { DocxReportFieldDropMode } from './lib/report-designer/field-drop';
export type {
  DocxReportFieldDefinition,
  DocxReportSchemaJson,
  DocxReportTemplateChange,
} from './lib/report-designer/report-designer-state';
export {
  DocxTitleBarLeftDirective,
  DocxTitleBarRightDirective,
} from './lib/title-bar-slots.directive';
export {
  DocxWorkspaceEndDirective,
  DocxWorkspaceStartDirective,
} from './lib/workspace-slots.directive';
export {
  DocxEditorRootDirective,
  type DocxEditorFonts,
  type DocxEditorRootMode,
  type DocxEditorTranslate,
} from './lib/root.directive';
export {
  injectDocxSource,
  injectFonts,
  type DocxFontOrigin,
  type DocxFontsInput,
  type DocxFontsSource,
  type DocxSource,
  type DocxSourceOptions,
  type DocxSourceState,
  type FontOriginInput,
} from './lib/fonts';
export { DocxEditorViewportComponent } from './lib/viewport.component';
export { DocxEditorContentComponent } from './lib/content.component';
export { DocxEditorWindowComponent, type DocxEditorWindowStyles } from './lib/window.component';
export { DocxEditorContext, injectDocxEditor } from './lib/context';
export { injectEditorEvent, injectEditorHostDocument, injectEditorState } from './lib/editor-state';
export { injectEditorCaret, type EditorCaret } from './lib/editor-caret';
export {
  injectEditorCommand,
  injectEditorValueCommand,
  injectHistoryGroup,
  type EditorCommandState,
  type EditorCommandTarget,
  type EditorValueCommandState,
  type EditorValueSlot,
  type HistoryGroupOptions,
  type HistoryGroupState,
} from './lib/editor-command';
export {
  DocxEditorI18n,
  DocxEditorI18nDirective,
  injectChromeDir,
  injectChromeTranslate,
  injectTranslation,
  provideDocxEditorI18n,
  type ChromeTranslate,
  type DocxEditorDirection,
  type DocxEditorI18nOptions,
  type DocxEditorTranslation,
} from './lib/i18n';
export { DocxSlotDirective } from './lib/slot.directive';
export { DocxEditorToolbarComponent } from './lib/toolbar/toolbar.component';
export {
  DocxToolbarButtonComponent,
  DocxToolbarSeparatorComponent,
} from './lib/toolbar/toolbar-button.component';
export { DocxToolbarActionComponent } from './lib/toolbar/toolbar-action.component';
export { DocxToolbarGroupDirective } from './lib/toolbar/toolbar-group.directive';
export { DocxChromeIconComponent } from './lib/toolbar/chrome-icon.component';
export {
  DocxToolbarFontFamilyComponent,
  DocxToolbarParagraphStyleComponent,
} from './lib/toolbar/toolbar-pickers.component';
export {
  DocxToolbarFontSizeComponent,
  DocxToolbarZoomComponent,
} from './lib/toolbar/toolbar-steppers.component';
export { DocxToolbarEditingModeComponent } from './lib/toolbar/toolbar-editing-mode.component';
export { DocxToolbarReviewersComponent } from './lib/toolbar/toolbar-reviewers.component';
export { DocxToolbarAddCommentComponent } from './lib/toolbar/toolbar-add-comment.component';
export {
  DocxToolbarFontColorComponent,
  DocxToolbarHighlightComponent,
} from './lib/toolbar/toolbar-colors.component';
export {
  DOCX_PARAGRAPH_DIALOG,
  DocxToolbarAlignmentComponent,
  DocxToolbarLineSpacingComponent,
} from './lib/toolbar/toolbar-paragraph.component';
export {
  DOCX_TOOLBAR_DIALOGS,
  DocxToolbarTableBorderColorComponent,
  DocxToolbarTableBorderStyleComponent,
  DocxToolbarTableBorderTargetComponent,
  DocxToolbarTableBorderWidthComponent,
  DocxToolbarTableCellFillComponent,
  DocxToolbarTableSplitCellComponent,
  injectTableBorderTargetLabel,
} from './lib/toolbar/toolbar-table.component';
export { DocxToolbarTableInsertComponent } from './lib/toolbar/toolbar-table-insert.component';
export { DocxEditorMenuComponent } from './lib/menu/menu-bar.component';
export { DocxMenuComponent } from './lib/menu/menu.component';
export { DocxMenuItemComponent } from './lib/menu/menu-item.component';
export { DocxMenuRowsDirective, type DocxMenuRowsContext } from './lib/menu/menu-host-rows';
export {
  DocxMenuGroupComponent,
  DocxMenuRowComponent,
  DocxMenuSeparatorComponent,
} from './lib/menu/menu-row.component';
export { DocxMenuSubmenuComponent } from './lib/menu/menu-submenu.component';
export { DocxMenuReviewersComponent } from './lib/menu/menu-pickers.component';
export type { DocxMenuTranslate } from './lib/menu/menu-state';
export { DocxEditorContextMenuComponent } from './lib/context-menu/context-menu.component';
export {
  DocxContextMenuCellAlignmentComponent,
  DocxContextMenuRowComponent,
  type ContextMenuPackagedRow,
} from './lib/context-menu/context-menu-row.component';
export { DocxContextMenuAddCommentComponent } from './lib/context-menu/context-menu-add-comment.component';
export {
  DocxContextMenuItemComponent,
  DocxContextMenuRowDirective,
  DocxContextMenuStartComponent,
} from './lib/context-menu/context-menu-item.component';
export {
  injectContextMenuAnchor,
  injectContextMenuHighlights,
  injectContextMenuTarget,
  type ContextMenuRowId,
} from './lib/context-menu/context-menu-state';
export type { ContextMenuAnchor } from './lib/context-menu/context-menu-target';
export { DocxEditorNavigationComponent } from './lib/navigation/navigation.component';
export {
  DocxNavigationCloseComponent,
  DocxNavigationFindComponent,
  DocxNavigationHeaderComponent,
  DocxNavigationHeadingsComponent,
  DocxNavigationTabComponent,
  DocxNavigationTabsComponent,
  DocxNavigationTitleComponent,
  DocxNavigationToggleComponent,
} from './lib/navigation/navigation-parts.component';
export { DocxNavigationGoToComponent } from './lib/navigation/navigation-goto.component';
export {
  injectNavigationPane,
  type NavigationPaneInjectOptions,
  type NavigationPaneState,
  type NavigationTab,
} from './lib/navigation/navigation-pane';
export {
  DocxDocumentOutlineComponent,
  DocxEditorDocumentOutlineComponent,
  OUTLINE_BUTTON_LEFT_OFFSET,
  OUTLINE_BUTTON_RESERVED_SPACE,
  OUTLINE_LEFT_OFFSET,
  OUTLINE_RESERVED_SPACE,
} from './lib/navigation/document-outline.component';
export {
  injectHighlights,
  type HighlightsSource,
  type HighlightsState,
} from './lib/highlights/highlights';
export { injectHighlightAt } from './lib/highlights/highlight-at';
export {
  findDocxKeywords,
  insertDocxKeyword,
  replaceDocxKeywords,
  type DocxKeywordApplied,
  type DocxKeywordMatch,
  type DocxKeywordOptions,
  type DocxKeywordRefusal,
  type DocxKeywordReplaceOutcome,
  type DocxKeywordValues,
} from './lib/keywords/keyword-replace';
export {
  restoreDocxKeywords,
  type DocxKeywordRestoreOutcome,
  type DocxKeywordRestoreRefusal,
} from './lib/keywords/keyword-restore';
export {
  injectDocxKeywords,
  type DocxKeywordsInjectOptions,
  type DocxKeywordsMode,
  type DocxKeywordsState,
} from './lib/keywords/keywords';
export {
  DocxEditorKeywordsComponent,
  KEYWORDS_PANE_WIDTH,
} from './lib/keywords/keywords-pane.component';
export type {
  DocxEditorKeywordsOptions,
  DocxKeywordKey,
} from './lib/keywords/keywords-pane-options';
export type { DocxEditorBrandInput, DocxEditorBrandOptions } from './lib/brand/brand-options';
export type { DocxBrandApplyEvent } from './lib/brand/brand-state';
export { DocxToolbarBrandComponent } from './lib/brand/brand-picker.component';
export {
  NAVIGATION_PANE_GAP,
  NAVIGATION_PANE_INSET,
  NAVIGATION_PANE_MIN_PAGE_ROOM,
  NAVIGATION_PANE_WIDTH,
  navigationPaneOverlays,
  navigationPaneReservation,
  navigationShift,
  type NavigationShiftInput,
} from './lib/navigation/navigation-geometry';
export { injectNavigationShift } from './lib/navigation/navigation-layout';
export {
  injectDocumentOutline,
  type DocumentOutlineResult,
  type OutlineHeading,
  type OutlineHeadingItem,
} from './lib/navigation/document-outline';
export {
  injectDocumentSearch,
  type DocumentSearchInjectOptions,
  type DocumentSearchResult,
} from './lib/navigation/document-search';
export {
  injectGoToBookmark,
  type GoToBookmarkOptions,
  type GoToBookmarkProblem,
  type GoToBookmarkState,
} from './lib/navigation/go-to-bookmark';
// Internal types that the protected members of the toolbar parts name. They are not API.
export type {
  BarGroup,
  BarItem,
  DefaultEntry,
  PanelRow,
  PanelSection,
  SlotOverrides,
} from './lib/toolbar/toolbar-arrangement';
export type { ToolbarArrangementKey } from './lib/toolbar/toolbar-parts';
export type { ModeOption } from './lib/toolbar/toolbar-editing-mode.component';
export type { PageSetupMarginField } from './lib/page-setup/page-setup-dialog.component';
export type {
  ParagraphInchField,
  ParagraphMixedKey,
  ParagraphPointField,
  ParagraphTabEntry,
} from './lib/paragraph/paragraph-dialog.component';
export type {
  WatermarkPreviewPage,
  WatermarkPreviewRect,
  WatermarkPreviewText,
} from './lib/watermark/watermark-dialog-model';
export type { DocxMenuBarState, MenuHandlers, MenuRegistration } from './lib/menu/menu-state';
export type {
  DocxNavigationContext,
  NavigationContextValue,
} from './lib/navigation/navigation-context';
export type { NavigationIntents } from './lib/navigation/navigation-focus';
export type { GoToGroupView, GoToRowView } from './lib/navigation/navigation-goto.component';
export {
  DocxEditorTextBlocksComponent,
  DocxTextBlockCardDirective,
  TEXT_BLOCKS_PANE_WIDTH,
  type DocxEditorTextBlocksOptions,
  type DocxTextBlockCardContext,
} from './lib/text-blocks/text-blocks.component';
export {
  snapOption,
  type DocxEditorResolvedSnapOptions,
  type DocxEditorSnapInput,
  type DocxEditorSnapOptions,
} from './lib/snap/snap-options';
export { DocxEditorTextBlockDropOverlayComponent } from './lib/text-blocks/text-block-drop-overlay.component';
export {
  evaluateTextBlockDropTarget,
  insertDocxTextBlock,
  insertDocxTextBlockAtPoint,
  type DocxTextBlock,
  type DocxTextBlockBoxPosition,
  type DocxTextBlockDropReason,
  type DocxTextBlockDropTarget,
  type DocxTextBlockInsertEvent,
  type DocxTextBlockInsertMode,
  type DocxTextBlockInsertResult,
  type DocxTextBlockInvalidRect,
} from './lib/text-blocks/text-block-insert';
export type {
  DocxTextBlockBoxFill,
  DocxTextBlockBoxOutline,
  DocxTextBlockBoxStyle,
} from './lib/text-blocks/text-block-box-style';
export type {
  ContextMenuEntry,
  ContextMenuRowOverride,
} from './lib/context-menu/context-menu.component';
export { ColorSplitBase, type ColorSplitConfig } from './lib/toolbar/toolbar-colors.component';
export { TableColorBase, TableControlBase } from './lib/toolbar/toolbar-table.component';
export { DocxTableChromeState, type TableSlotState } from './lib/toolbar/table-chrome-state';
export {
  injectFontFamily,
  injectParagraphStyle,
  injectZoom,
  type FontFamilyState,
  type ParagraphStyleOption,
  type ParagraphStyleState,
  type ZoomState,
} from './lib/toolbar/picker-state';
export {
  DOCX_TOOLBAR_PLACEMENT,
  injectToolbarLabel,
  type DocxToolbarPlacement,
  type DocxToolbarTranslate,
} from './lib/toolbar/toolbar-context';
export {
  injectEditorColorMode,
  injectScopeClassName,
  type DocxEditorColorMode,
  type EditorColorModeState,
  type ResolvedColorMode,
} from './lib/color-mode';
// The engine and i18n types that the signatures above use, so a host can name them without a
// second import path. These are type exports only: the engine stays one peer copy.
export type {
  DocumentChange,
  DocumentHandle,
  DocumentOpenFailure,
  DocumentOpenFailureReason,
  DocumentSource,
  DocxBrand,
  DocxBrandApplyPolicy,
  DocxBrandColors,
  DocxBrandFonts,
  DocxBrandFurniture,
  DocxBrandLogo,
  DocxBrandLogoPlacement,
  DocxBrandPageNumber,
  Editor,
  EditorCommand,
  EditorError,
  EditorEvents,
  EditorExecOptions,
  EditorFontError,
  EditorScope,
  EditorSnapshot,
  ExecResult,
  FontConfiguration,
  HeaderFooterState,
  PageSetup,
  Watermark,
  WatermarkState,
  ZoomMode,
} from '@docx-editor.dev/core/contracts/editor';
export type {
  ChromeExportFormat,
  ChromeExportHandlers,
  ChromeSlotId,
  ContentLockPolicy,
  DocxEditorConfig,
  DocxEditorInstance,
  EditorModule,
  FieldResultsMode,
  FontConfigurationFragment,
  FontOrigin,
  FontResolver,
  FontShapingOptions,
  HistoryGroupBindingOptions,
  ImageDecodePort,
  LockedControlNavigation,
  MarkedFontResolver,
  ObjectSlotValueMap,
  ParagraphDialogFields,
  ParagraphDialogMixed,
  ParagraphFlagState,
  ParagraphFormatRead,
  ParagraphFormatUpdate,
  ParagraphTabStop,
  ToolbarValueMap,
} from '@docx-editor.dev/core/editor';
export type { LocaleStrings, TFunction, Translations } from '@docx-editor.dev/core/i18n';
// Highlight and search values of the engine, for `injectHighlights` and `injectDocumentSearch`.
export { HIGHLIGHT_REFRESH_MS, SEARCH_DEBOUNCE_MS } from '@docx-editor.dev/core/editor';
export type {
  AnchorHighlightAnimation,
  AnchorHighlightOptions,
  ClearAnchorHighlightOptions,
  DocumentSearchFindOptions,
  DocumentSearchHighlight,
  DocumentSearchNavigateOptions,
  DocumentSearchOptions,
  HighlightHit,
  HighlightKind,
  HighlightOptions,
  HighlightRange,
  HighlightRect,
  HighlightResult,
  HighlightSource,
  NavigateHighlightCommand,
  TextMatch,
} from '@docx-editor.dev/core/editor';
export {
  DOCX_EDITOR_POPUPS,
  injectDocxEditorPopups,
  provideDocxEditorPopups,
  type DocxEditorPopup,
  type DocxEditorPopupEntry,
  type DocxEditorPopups,
} from './lib/popups/popup-config';
export {
  DocxDialogApplyDirective,
  DocxDialogCancelDirective,
  DocxDialogFieldDirective,
  DocxDialogOutletDirective,
  DocxDialogPartDirective,
  DocxDialogResetDirective,
  injectDialog,
  type DialogCustomizationProps,
  type DialogPartProps,
  type DocxDialogState,
} from './lib/dialog/dialog-parts';
export { DocxNativeDialogComponent } from './lib/dialog/native-dialog.component';
export { DocxEditorDialogBase } from './lib/dialog/packaged-dialog';
export type { DocxEditorDialogKind } from './lib/dialog/dialog-host';
export {
  injectPageSetup,
  type PageSetupState,
  type PageSetupUpdate,
} from './lib/page-setup/page-setup';
export {
  DocxEditorPageSetupDialogComponent,
  injectPageSetupDialog,
  type PageSetupDialogFields,
} from './lib/page-setup/page-setup-dialog.component';
export { injectParagraphFormat, type ParagraphFormatState } from './lib/paragraph/paragraph-format';
export {
  injectParagraphIndent,
  type IndentUpdate,
  type ParagraphIndentState,
} from './lib/paragraph/paragraph-indent';
export {
  DocxEditorParagraphDialogComponent,
  injectParagraphDialog,
  type ParagraphDialogState,
} from './lib/paragraph/paragraph-dialog.component';
export { injectWatermark, type WatermarkCommandState } from './lib/watermark/watermark';
export {
  DEFAULT_WATERMARK_PRESETS,
  type WatermarkDialogFields,
  type WatermarkDialogKind,
  type WatermarkDialogLayout,
} from './lib/watermark/watermark-dialog-model';
export { DocxEditorWatermarkPreviewComponent } from './lib/watermark/watermark-preview.component';
export {
  DocxEditorWatermarkDialogComponent,
  injectWatermarkDialog,
  type WatermarkDialogFieldName,
} from './lib/watermark/watermark-dialog.component';
export { injectBookmarks, type BookmarksState } from './lib/bookmark/bookmarks';
export {
  DocxEditorBookmarkDialogComponent,
  injectBookmarkDialog,
  type BookmarkDialogFields,
  type BookmarkDialogState,
} from './lib/bookmark/bookmark-dialog.component';
export {
  DocxEditorSplitCellDialogComponent,
  injectSplitCellDialog,
  type SplitCellDialogFields,
  type SplitCellDialogState,
} from './lib/split-cell/split-cell-dialog.component';
export {
  DocxEditorTextFormFieldDialogComponent,
  injectTextFormFieldDialog,
  type TextFormFieldDialogFields,
} from './lib/text-form-field/text-form-field-dialog.component';
export { DocxEditorInvalidTextFormFieldDialogComponent } from './lib/text-form-field/invalid-text-form-field-dialog.component';
export { DocxEditorExportDialogComponent } from './lib/export/export-dialog.component';
export { DocxEditorPrintDialogComponent } from './lib/print/print-dialog.component';
export {
  injectHyperlinkPopup,
  injectHyperlinkPopupInstance,
  isFieldLink,
  type HyperlinkPopup,
  type HyperlinkPopupAnchor,
  type HyperlinkPopupMode,
  type HyperlinkPopupState,
} from './lib/hyperlink/hyperlink-state';
export {
  DocxHyperlinkApplyDirective,
  DocxHyperlinkCancelDirective,
  DocxHyperlinkCopyDirective,
  DocxHyperlinkEditDirective,
  DocxHyperlinkPartDirective,
  DocxHyperlinkUnlinkDirective,
  DocxHyperlinkUrlDirective,
} from './lib/hyperlink/hyperlink-parts';
export { DocxEditorHyperlinkComponent } from './lib/hyperlink/hyperlink.component';
export { DocxEditorEquationComponent } from './lib/equation/equation.component';
export { DocxEditorHeaderFooterChromeComponent } from './lib/header-footer/header-footer-chrome.component';
export { injectHeaderFooterState } from './lib/header-footer/header-footer-state';
export {
  injectScopedChromeAnchor,
  type ScopedChromeAnchorPlacement,
} from './lib/header-footer/scoped-chrome-anchor';
export { DocxEditorNotesChromeComponent } from './lib/notes/notes-chrome.component';
export { DocxEditorNotesContextMenuComponent } from './lib/notes/notes-context-menu.component';
export { DocxEditorNotePreviewComponent } from './lib/notes/note-preview.component';
export { DocxEditorNotePropertiesDialogComponent } from './lib/notes/note-properties-dialog.component';
export {
  injectNotePropertiesState,
  injectNoteScopeState,
  type NotePropertiesState,
  type NoteScope,
} from './lib/notes/note-scope-state';
export {
  emuToPoints,
  normalizeImageBytes,
  pointsToEmu,
  type NormalizedImagePayload,
} from './lib/images/normalize-image';
export { DocxImageInsert, injectImageInsert } from './lib/images/image-insert';
export { DocxEditorImageInsertErrorDialogComponent } from './lib/images/image-insert-error-dialog.component';
export {
  DocxToolbarImageInsertComponent,
  DocxToolbarImagePropertiesComponent,
} from './lib/images/toolbar-image-buttons.component';
export { DocxToolbarImageWrapComponent } from './lib/images/toolbar-image-wrap.component';
export {
  DocxEditorImageAltTextPopupComponent,
  DocxToolbarImageAltTextComponent,
} from './lib/images/toolbar-image-alt-text.component';
export { DocxEditorImagePropertiesDialogComponent } from './lib/images/image-properties-dialog.component';
export type { ImagePropertiesDialogFields } from './lib/images/image-properties-model';
export type { ImageWrapTarget } from '@docx-editor.dev/core/editor';
// Shape and chart controls, the color picker, the panes, and the side panel.
export {
  DOCX_OBJECT_CONTROL_VARIANT,
  injectObjectControl,
  type ObjectButtonPartProps,
  type ObjectControlProps,
  type ObjectControlState,
  type ObjectControlVariant,
  type ObjectSlotId,
  type ObjectToggleControl,
  type UseObjectControlReturn,
} from './lib/objects/object-control';
export {
  DocxObjectButtonPart,
  DocxObjectPart,
  type ObjectPartComponent,
  type ObjectTranslate,
} from './lib/objects/object-part';
export {
  DOCX_COLOR_PICKER,
  DocxColorPickerComponent,
  DocxColorPickerContentComponent,
  DocxColorPickerGridComponent,
  DocxColorPickerHexInputComponent,
  DocxColorPickerNoColorComponent,
  DocxColorPickerSwatchComponent,
  DocxColorPickerTriggerComponent,
  type ColorPickerNoColorKind,
  type ColorPickerValue,
} from './lib/objects/color-picker.component';
export {
  DocxEditorShapeFillComponent,
  DocxEditorShapeFillTransparencyComponent,
  DocxEditorShapeOutlineColorComponent,
  DocxEditorShapeOutlineDashComponent,
  DocxEditorShapeOutlineWidthComponent,
  type ShapeColorPartProps,
  type ShapePartProps,
} from './lib/objects/shape-parts.component';
export {
  DocxEditorChartAxesComponent,
  DocxEditorChartCategoryAxisTitleComponent,
  DocxEditorChartDataLabelsComponent,
  DocxEditorChartGridlinesComponent,
  DocxEditorChartLegendComponent,
  DocxEditorChartSeriesColorsComponent,
  DocxEditorChartTitleComponent,
  DocxEditorChartTypeComponent,
  DocxEditorChartValueAxisTitleComponent,
  type ChartPartProps,
  type ChartSeriesColorsProps,
  type ChartTogglePartProps,
  DocxChartAxisTitlePart,
} from './lib/objects/chart-parts.component';
export { DocxEditorChartDataComponent } from './lib/objects/chart-data.component';
export { DocxToolbarChartInsertComponent } from './lib/objects/toolbar-chart-insert.component';
export {
  CHART_TYPE_CHOICES,
  PANE_SECTIONS,
  SHAPE_OUTLINE_DASHES,
  SHAPE_OUTLINE_WIDTHS,
  chartTypeLabelKey,
  paneSections,
} from '@docx-editor.dev/core/editor';
export {
  DocxEditorPaneSectionsComponent,
  OBJECT_SLOT_PARTS,
  type DocxEditorPaneSectionsProps,
  type PaneSectionView,
} from './lib/objects/pane-sections.component';
export {
  DocxEditorChartPaneComponent,
  DocxEditorShapePaneComponent,
  type DocxEditorChartPaneProps,
  type DocxEditorShapePaneProps,
} from './lib/objects/object-panes.component';
export {
  injectSelectedChart,
  injectSelectedShape,
  type SelectedChartSignals,
  type SelectedShapeSignals,
} from './lib/objects/selected-object';
export {
  DocxEditorSidePanelComponent,
  injectPaneRequest,
  type DocxEditorSidePanelProps,
} from './lib/objects/side-panel.component';
export type {
  ChartColor,
  ChartData,
  ChartFormat,
  ChartFormatChange,
  ChartPaneChange,
  ChartType,
  ColorPick,
  EditorPaneId,
  ObjectSlotReadValueMap,
  ObjectToggleSlotId,
  PaneRequest,
  PaneRequestListenerOptions,
  PaneSection,
  PaneSectionId,
  PaneSectionIds,
  SelectedChartCommand,
  SelectedChartState,
  SelectedShapeCommand,
  ShapeFillState,
  ShapeFormatState,
  ShapeOutlineDash,
  ShapeOutlineState,
  ShapePaneChange,
} from '@docx-editor.dev/core/editor';
export {
  CONTENT_CONTROL_SLOTS,
  injectContentControl,
  type ContentControlChrome,
  type ContentControlInspectorState,
  type ContentControlLock,
  type ContentControlSlotId,
} from './lib/content-control/content-control-state';
export {
  DocxContentControlCloseDirective,
  DocxContentControlPartDirective,
  DocxContentControlRemoveDirective,
  DocxEditorContentControlComponent,
  type ContentControlPartName,
} from './lib/content-control/content-control.component';
export { DocxToolbarContentControlInspectorComponent } from './lib/content-control/toolbar-content-control-inspector.component';
export {
  injectContentControlWidget,
  type ContentControlWidgetEntry,
  type ContentControlWidgetState,
} from './lib/content-control/content-control-widget-state';
export {
  DocxContentControlWidgetApplyDirective,
  DocxContentControlWidgetCancelDirective,
  DocxContentControlWidgetDayDirective,
  DocxContentControlWidgetItemDirective,
  DocxContentControlWidgetNextMonthDirective,
  DocxContentControlWidgetPartComponent,
  DocxContentControlWidgetPartDirective,
  DocxContentControlWidgetPictureDirective,
  DocxContentControlWidgetPreviousMonthDirective,
  DocxContentControlWidgetTodayDirective,
  type ContentControlWidgetPartName,
} from './lib/content-control/content-control-widget-parts';
export { DocxEditorContentControlWidgetComponent } from './lib/content-control/content-control-widget.component';
export { DocxEditorPageNumberComponent } from './lib/page-number/page-number.component';
export {
  DocxVerticalRulerComponent,
  RULER_WIDTH,
  type RulerMarker,
  type VerticalRulerMarkerView,
  type VerticalRulerTickView,
} from './lib/ruler/vertical-ruler.component';
export type {
  RulerMarginDrag,
  PendingMargins,
  RulerMarginSide,
} from './lib/ruler/ruler-margin-drag';
export {
  DocxEditorHorizontalRulerComponent,
  DocxEditorVerticalRulerComponent,
  DocxRulerFrameComponent,
} from './lib/ruler/rulers.component';
export {
  DocxHorizontalRulerComponent,
  type HorizontalRulerDragTip,
  type HorizontalRulerMarker,
} from './lib/ruler/horizontal-ruler.component';
export type {
  HorizontalRulerHandleView,
  HorizontalRulerTabView,
  HorizontalRulerTickView,
  RulerStyle,
  RulerTabStop,
} from './lib/ruler/horizontal-ruler-view';
export type { RulerIndentDrag } from './lib/ruler/ruler-indent-drag';
export {
  generateRulerTicks,
  rulerPageBox,
  PX_PER_CM,
  PX_PER_INCH,
  type RulerTick,
  type RulerUnit,
} from '@docx-editor.dev/core/editor';
export {
  DocxEditorLoadingComponent,
  DocxEditorLoadingSpinnerComponent,
  DocxLoadingIndicatorDirective,
  DocxLoadingScreenDirective,
} from './lib/loading/loading.component';
export { DocxEditorFontNoticeComponent } from './lib/loading/font-notice.component';
export { LOADING_SNAPSHOT } from '@docx-editor.dev/core/editor';
export {
  DocxEditorOpenFailureComponent,
  DocxOpenFailureActionDirective,
  DocxOpenFailureActionsDirective,
  DocxOpenFailureContentDirective,
  type DocxEditorOpenFailureContext,
  type DocxEditorOpenFailureMessage,
  type DocxOpenFailureTemplateContext,
} from './lib/open-failure/open-failure.component';
export {
  injectOpenFailure,
  type OpenFailureOptions,
  type OpenFailureState,
} from './lib/open-failure/open-failure';
export {
  DocxEditorAuthorStyleDirective,
  DocxEditorColorByChangeTypeDirective,
} from './lib/review/author-style.directive';
export { injectReviewAuthors } from './lib/review/review-authors';
export {
  REVIEW_MARKERS_GUTTER,
  REVIEW_PANE_GUTTER,
  reviewGutter,
  type ReviewGutter,
  type ReviewGutterInput,
} from './lib/review/review-gutter';
export { injectReviewGutter } from './lib/review/review-gutter-live';
export { injectCommentDraftRequest } from './lib/review/comment-draft-request';
export { ReviewRailContext, type ReviewRailRegistry } from './lib/review/review-rail';
export { DocxEditorReviewPaneComponent } from './lib/review/review-pane.component';
export { DocxEditorRevisionMarkupDirective } from './lib/review/revision-markup.directive';
export {
  DocxEditorRevisionMarkupDialogComponent,
  injectRevisionMarkupDialog,
  type RevisionMarkupDialogState,
} from './lib/review/revision-markup-dialog.component';
export type {
  RevisionChangedLinesMark,
  RevisionDeletionMark,
  RevisionMarkupChromeHandlers,
  RevisionMarkupColor,
  RevisionMarkupDialogSession,
  RevisionMarkupMark,
  RevisionMarkupNamedColor,
  RevisionMarkupOptions,
  ResolvedRevisionMarkup,
} from '@docx-editor.dev/core/editor';
export {
  DocxEditorCompareDocumentsDialogComponent,
  injectCompareDocumentsDialog,
  type CompareDocumentsDialogState,
  type CompareDocumentsDialogValues,
} from './lib/review/compare-documents-dialog.component';
export type {
  CompareDocumentsChromeHandlers,
  CompareDocumentsDialogSession,
  CompareDocumentsEngineErrorCode,
  CompareDocumentsErrorCode,
  CompareDocumentsRefusalReason,
  CompareDocumentsOutcome,
  CompareDocumentsRequest,
} from '@docx-editor.dev/core/editor';
export { createDocumentRefresh, DocumentRefreshError } from '@docx-editor.dev/core/editor';
export type {
  DocumentRefresh,
  DocumentRefreshState,
  RefreshSubmission,
  RefreshUpdate,
  RefreshRefusal,
  RefreshRefusalFields,
  RefreshRefusalReason,
  RefreshUpdateMode,
  RefreshResult,
  RefreshFailureCode,
  RefreshChange,
  RefreshChangeInput,
  RefreshLocation,
  RefreshHighlightOptions,
  RefreshHighlightAnimation,
  ClearRefreshHighlightsOptions,
  NavigateToChangeOptions,
} from '@docx-editor.dev/core/editor';
export type {
  ReviewAuthorInfo,
  RevisionAuthorAssignments,
  RevisionAuthorStyle,
  RevisionStyles,
} from '@docx-editor.dev/core/editor';
export { DocxEditorUnsupportedElementDirective } from './lib/unsupported/unsupported-element.directive';
export type { DocxUnsupportedElementContext } from './lib/unsupported/unsupported-element-registry';
export type {
  UnsupportedElement,
  UnsupportedElementLayout,
  UnsupportedElementRule,
} from '@docx-editor.dev/core/editor';
