import { NgTemplateOutlet } from '@angular/common';
import {
  ChangeDetectionStrategy,
  Component,
  NgZone,
  ViewEncapsulation,
  booleanAttribute,
  computed,
  contentChild,
  effect,
  inject,
  input,
  linkedSignal,
  model,
  output,
  viewChild,
  type InputSignal,
  type InputSignalWithTransform,
  type ModelSignal,
  type Signal,
  type TemplateRef,
  type WritableSignal,
} from '@angular/core';
import type {
  DocumentChange,
  DocumentHandle,
  DocumentOpenFailure,
  DocumentSource,
  Editor,
  EditorCommand,
  EditorError,
  EditorExecOptions,
  EditorFontError,
  EditorScope,
  EditorSnapshot,
  ExecResult,
  ZoomMode,
} from '@docx-editor.dev/core/contracts/editor';
import {
  LOADING_SNAPSHOT,
  editorHostDocument,
  type ChromeExportHandlers,
  type ContentLockPolicy,
  type DocumentSearchHighlight,
  type DocxEditorInstance,
  type EditorModule,
  type FieldResultsMode,
  type FontShapingOptions,
  type ImageDecodePort,
  type LockedControlNavigation,
  type ResolvedRevisionMarkup,
  type ReviewDisplayMode,
  type RevisionMarkupOptions,
} from '@docx-editor.dev/core/editor';
import type { TFunction, Translations } from '@docx-editor.dev/core/i18n';
import type { DocxEditorColorMode } from './color-mode';
import { DocxEditorContentControlComponent } from './content-control/content-control.component';
import { DocxEditorContentComponent } from './content.component';
import { DOCX_EDITOR_SCOPED } from './context';
import { DocxEditorContextMenuComponent } from './context-menu/context-menu.component';
import { DocxEditorEquationComponent } from './equation/equation.component';
import { DocxEditorHeaderFooterChromeComponent } from './header-footer/header-footer-chrome.component';
import { DocxEditorHyperlinkComponent } from './hyperlink/hyperlink.component';
import { DocxEditorI18n, injectChromeDir, type DocxEditorDirection } from './i18n';
import { DocxEditorFontNoticeComponent } from './loading/font-notice.component';
import {
  DocxEditorLoadingComponent,
  DocxLoadingIndicatorDirective,
  warnLoadingIndicatorWithoutChrome,
} from './loading/loading.component';
import { DocxEditorMenuComponent } from './menu/menu-bar.component';
import type { DocxMenuTranslate } from './menu/menu-state';
import type { NavigationTab } from './navigation/navigation-pane';
import { DocxEditorNavigationComponent } from './navigation/navigation.component';
import { DocxEditorNotesChromeComponent } from './notes/notes-chrome.component';
import {
  DocxEditorOpenFailureComponent,
  DocxOpenFailureActionsDirective,
  warnOpenFailureActions,
  type DocxEditorOpenFailureMessage,
  type DocxOpenFailureTemplateContext,
} from './open-failure/open-failure.component';
import { DocxEditorPageNumberComponent } from './page-number/page-number.component';
import { DOCX_EDITOR_POPUPS, type DocxEditorPopups } from './popups/popup-config';
import {
  PACKAGED_REVISION_STYLE_REGISTRY,
  RevisionStyleRegistry,
} from './review/revision-style-registry';
import {
  DocxEditorRootDirective,
  type DocxEditorFonts,
  type DocxEditorRootMode,
  type DocxEditorTranslate,
} from './root.directive';
import {
  DocxEditorHorizontalRulerComponent,
  DocxEditorVerticalRulerComponent,
} from './ruler/rulers.component';
import type { DocxTextBlockBoxStyle } from './text-blocks/text-block-box-style';
import {
  insertDocxTextBlock,
  insertDocxTextBlockAtPoint,
  textBlockFromSelection,
  type DocxTextBlock,
  type DocxTextBlockInsertEvent,
  type DocxTextBlockInsertMode,
  type DocxTextBlockInsertResult,
} from './text-blocks/text-block-insert';
import {
  DocxEditorTextBlocksComponent,
  textBlocksOption,
  type DocxEditorTextBlocksOptions,
} from './text-blocks/text-blocks.component';
import { DocxTitleBarLeftDirective, DocxTitleBarRightDirective } from './title-bar-slots.directive';
import { DocxEditorToolbarComponent } from './toolbar/toolbar.component';
import {
  PACKAGED_UNSUPPORTED_REGISTRY,
  UnsupportedElementRegistry,
} from './unsupported/unsupported-element-registry';
import { DocxEditorViewportComponent } from './viewport.component';

/**
 * The DOCX bytes that `<docx-editor>` accepts.
 *
 * @public
 */
export type DocxEditorDocument = ArrayBuffer | Uint8Array;

/**
 * The host editing mode. `'edit'` allows edits. `'view'` shows the pages read-only.
 * `'suggesting'` records edits as tracked changes by the `author`.
 *
 * @public
 */
export type DocxEditorMode = DocxEditorRootMode;

/**
 * The options of the menu bar in `<docx-editor>`. Each field sets the input or output of
 * `div[docxEditorMenu]` with the same name.
 *
 * @public
 */
export interface DocxEditorMenuOptions {
  /** Render the registry menus. With `false`, the bar is empty. Defaults to `true`. */
  readonly preset?: boolean;
  /** Move the menus that do not fit into one "⋯" menu. Defaults to `true`. */
  readonly overflow?: boolean;
  /** Your own labels. A key that this function does not answer uses the active catalog. */
  readonly t?: DocxMenuTranslate;
  /** The name of the saved file. `.docx` is added. Defaults to the name of the opened file. */
  readonly fileName?: string;
  /** Replaces File > Open and Ctrl+O. */
  readonly openHandler?: () => void;
  /** Replaces File > Save and Ctrl+S. */
  readonly saveHandler?: () => void;
  /** Opens page setup from File > Page setup. Without it, the row is disabled. */
  readonly pageSetupHandler?: (trigger: HTMLElement | null) => void;
  /** Opens the paragraph dialog from Format > Paragraph. */
  readonly paragraphDialogHandler?: (trigger: HTMLElement | null) => void;
  /** Opens the watermark dialog from Insert > Watermark. Without it, the row is disabled. */
  readonly watermarkDialogHandler?: (trigger: HTMLElement | null) => void;
  /** The converters of File > Export. File > Print also uses the PDF handler. */
  readonly exporters?: ChromeExportHandlers;
  /** Whether File > Print first asks which markup prints and whether comments print. */
  readonly printSettings?: boolean;
  /** Replaces Help > Report issue. */
  readonly reportIssueHandler?: () => void;
  /** Show Help > Report issue. Defaults to `true`. */
  readonly reportIssue?: boolean;
  /** Receives the file that the user picks in File > Open, before the editor loads it. */
  readonly onOpenFile?: (file: File) => void;
}

/**
 * The options of the context menu in `<docx-editor>`. Each field sets the input or output of
 * `div[docxEditorContextMenu]` with the same name.
 *
 * @public
 */
export interface DocxEditorContextMenuOptions {
  /** Render the packaged rows. With `false`, the menu is empty. Defaults to `true`. */
  readonly preset?: boolean;
  /** Do not open. A right-click then shows the browser's menu. */
  readonly disabled?: boolean;
  /** Your own labels. A key that this function does not answer uses the active catalog. */
  readonly t?: DocxMenuTranslate;
  /** More classes for the panel. */
  readonly className?: string;
  /** Opens your own split cells dialog. Defaults to the editor's split cells dialog. */
  readonly splitCellHandler?: () => void;
  /** Receives `true` when the menu opens and `false` when it closes. */
  readonly onOpenChange?: (open: boolean) => void;
}

/**
 * The options of the navigation pane in `<docx-editor>`. Each field sets the input or output of
 * `<docx-editor-navigation>` with the same name.
 *
 * @public
 */
export interface DocxEditorNavigationOptions {
  /** Your own labels. A key that this function does not answer uses the active catalog. */
  readonly t?: DocxEditorTranslate;
  /** Show the disc that opens the closed pane. Defaults to `true`. */
  readonly toggle?: boolean;
  /** Which Find matches to highlight while the Find tab is open. Defaults to `'all'`. */
  readonly searchHighlight?: DocumentSearchHighlight;
  /** Whether Ctrl+F (Cmd+F on macOS) opens the pane on the Find tab. Defaults to `true`. */
  readonly findShortcut?: boolean;
  /** Whether Ctrl+G (Cmd+Option+G on macOS) opens the pane on the Go to tab. Defaults to `true`. */
  readonly goToShortcut?: boolean;
  /** The width of the panel, in px. Defaults to `NAVIGATION_PANE_WIDTH`. */
  readonly paneWidth?: number;
  /** The open state of an uncontrolled pane at the start. */
  readonly defaultOpen?: boolean;
  /** The tab of an uncontrolled pane at the start. */
  readonly defaultTab?: NavigationTab;
  /** The open state. Set it to control the pane: a request then only calls `onOpenChange`. */
  readonly open?: boolean;
  /** The tab. Set it to control the tab: a request then only calls `onTabChange`. */
  readonly tab?: NavigationTab;
  /** Receives `true` when the pane asks to open and `false` when it asks to close. */
  readonly onOpenChange?: (open: boolean) => void;
  /** Receives the tab that the pane asks for. */
  readonly onTabChange?: (tab: NavigationTab) => void;
}

/**
 * The options of the open-failure dialog in `<docx-editor>`. Each field sets the input or output
 * of `<docx-editor-open-failure>` with the same name.
 *
 * @public
 */
export interface DocxEditorOpenFailureOptions {
  /** The dialog title. Defaults to the translated `openFailure.title`. */
  readonly title?: string;
  /** Your own message in place of the packaged one. */
  readonly message?: DocxEditorOpenFailureMessage;
  /** Show the stable error code below the message. Defaults to `true`. */
  readonly showCode?: boolean;
  /** The label of the **Close** button. Defaults to the translated `common.close`. */
  readonly closeLabel?: string;
  /** Show the packaged **Close** button. Defaults to `true`. */
  readonly showClose?: boolean;
  /** Your own buttons before **Close**. A `docxOpenFailureActions` template wins. */
  readonly actions?: TemplateRef<DocxOpenFailureTemplateContext>;
  /** Your own dialog content in place of the packaged header, message, and buttons. */
  readonly content?: TemplateRef<DocxOpenFailureTemplateContext>;
  /** Classes for the dialog element, after the packaged `docx-dialog` class. */
  readonly className?: string;
  /** Inline styles for the dialog element. */
  readonly styles?: Readonly<Record<string, string>>;
  /** Your own labels. Defaults to the active translations. */
  readonly t?: TFunction;
  /** Receives the refused open when the user closes the dialog. */
  readonly onDismiss?: (failure: DocumentOpenFailure) => void;
}

/** `true` or an attribute without a value shows the part with its defaults; `false` removes it. */
function partOption<T extends object>(value: boolean | string | T | null | undefined): T | null {
  if (value !== null && typeof value === 'object') return value;
  return booleanAttribute(value ?? true) ? ({} as T) : null;
}

/**
 * A complete paginated DOCX editor. It composes the public parts — `docxEditorRoot`,
 * `div[docxEditorMenu]`, `fieldset[docxEditorToolbar]`, `<docx-editor-viewport>`,
 * `<docx-editor-content>`, `div[docxEditorContextMenu]`, and the popups of the registry — so a
 * host that composes its own editor reaches the same behavior. The engine in `@docx-editor.dev/core` reads, lays out,
 * paints, and edits the document.
 *
 * While a document opens, a loading screen covers the workspace. Put an
 * `<ng-template docxLoadingIndicator>` inside the element to replace its spinner. A notice above
 * the workspace lists the fonts that the pages show with substitutes. A dialog explains a file
 * that the engine refused to open. Put an `<ng-template docxEditorUnsupportedElement>` inside the
 * element to show your own content over content that the editor cannot show.
 *
 * The engine runs outside the Angular zone when zone.js is present. Only the outputs and the
 * state that templates read enter the zone again.
 *
 * @example
 * ```html
 * <docx-editor [document]="bytes()" mode="edit" [zoom]="1.5" (change)="dirty.set(true)" />
 * ```
 *
 * @public
 */
@Component({
  selector: 'docx-editor',
  changeDetection: ChangeDetectionStrategy.OnPush,
  encapsulation: ViewEncapsulation.None,
  imports: [
    NgTemplateOutlet,
    DocxEditorRootDirective,
    DocxEditorMenuComponent,
    DocxEditorToolbarComponent,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    DocxEditorContextMenuComponent,
    DocxEditorNavigationComponent,
    DocxEditorTextBlocksComponent,
    DocxEditorHeaderFooterChromeComponent,
    DocxEditorNotesChromeComponent,
    DocxEditorPageNumberComponent,
    DocxEditorLoadingComponent,
    DocxEditorFontNoticeComponent,
    DocxEditorOpenFailureComponent,
    DocxEditorHorizontalRulerComponent,
    DocxEditorVerticalRulerComponent,
  ],
  providers: [
    DocxEditorI18n,
    UnsupportedElementRegistry,
    { provide: PACKAGED_UNSUPPORTED_REGISTRY, useExisting: UnsupportedElementRegistry },
    RevisionStyleRegistry,
    { provide: PACKAGED_REVISION_STYLE_REGISTRY, useExisting: RevisionStyleRegistry },
  ],
  // The wrapper below carries the scope class, so the parts inside do not add it again.
  viewProviders: [{ provide: DOCX_EDITOR_SCOPED, useValue: true }],
  styles: `
    docx-editor {
      display: block;
    }
  `,
  template: `
    <div
      class="docx-editor"
      data-testid="docx-editor"
      [class.dark]="dark()"
      [attr.dir]="chromeDir() ?? null"
      style="display: flex; flex-direction: column; height: 100%; width: 100%; background-color: var(--doc-bg)"
    >
      @if (document() !== null) {
        <ng-container
          docxEditorRoot
          [document]="document() ?? undefined"
          [mode]="mode()"
          [colorMode]="colorMode()"
          [locale]="locale()"
          [translate]="translate()"
          [author]="author()"
          [zoom]="zoom()"
          [zoomMode]="zoomMode()"
          [fieldResults]="fieldResults()"
          [contentLockPolicy]="contentLockPolicy()"
          [lockedControlNavigation]="lockedControlNavigation()"
          [fonts]="fonts()"
          [fontShaping]="fontShaping()"
          [modules]="modules()"
          [imageDecodePort]="imageDecodePort()"
          [revisionMarkup]="revisionMarkup()"
          [reviewDisplayMode]="reviewDisplayMode()"
          [popups]="packagedPopups()"
          (ready)="ready.emit($event)"
          (change)="change.emit($event)"
          (selectionChange)="selectionChange.emit($event)"
          (error)="error.emit($event)"
          (openFailure)="openFailure.emit($event)"
          (fontError)="fontError.emit($event)"
          (revisionMarkupChange)="revisionMarkupChange.emit($event)"
        >
          @if (chrome()) {
            <div
              data-testid="docx-editor-chrome-band"
              style="flex: none; display: flex; flex-direction: column; position: relative; z-index: var(--doc-z-overlay); background-color: var(--doc-surface); border-bottom: 1px solid var(--doc-border); box-shadow: 0 1px 3px var(--doc-shadow-subtle)"
            >
              <div
                style="display: flex; align-items: center; gap: 8px; padding: 4px 12px 0; color: var(--doc-text)"
              >
                @if (titleBarLeft(); as left) {
                  <ng-container [ngTemplateOutlet]="left.template" />
                }
                <div style="display: flex; flex-direction: row; flex: 1; min-width: 0; gap: 2px">
                  <input
                    type="text"
                    data-testid="docx-editor-title"
                    style="min-width: 10rem; font: inherit; color: inherit; background-color: transparent; border: 1px solid transparent; border-radius: 4px; padding: 2px 6px"
                    [attr.aria-label]="t()('titleBar.documentNameAriaLabel')"
                    [placeholder]="t()('titleBar.untitled')"
                    [value]="title() ?? ''"
                    (input)="onTitleInput($event)"
                  />
                  @if (menu(); as bar) {
                    <div
                      docxEditorMenu
                      style="min-width: 0"
                      [preset]="bar.preset ?? true"
                      [overflow]="bar.overflow ?? true"
                      [t]="bar.t"
                      [fileName]="bar.fileName ?? title()"
                      [openHandler]="bar.openHandler"
                      [saveHandler]="bar.saveHandler"
                      [pageSetupHandler]="bar.pageSetupHandler"
                      [paragraphDialogHandler]="bar.paragraphDialogHandler"
                      [watermarkDialogHandler]="bar.watermarkDialogHandler"
                      [exporters]="bar.exporters"
                      [printSettings]="bar.printSettings"
                      [reportIssueHandler]="bar.reportIssueHandler"
                      [reportIssue]="bar.reportIssue ?? true"
                      (openFile)="bar.onOpenFile?.($event)"
                    ></div>
                  }
                </div>
                @if (titleBarRight(); as right) {
                  <ng-container [ngTemplateOutlet]="right.template" />
                }
              </div>
              <div>
                <fieldset docxEditorToolbar></fieldset>
              </div>
            </div>
            @if (rulers()) {
              <div
                data-testid="docx-editor-ruler-row"
                style="flex: none; min-height: 34px; padding: 6px 0 2px; overflow: hidden; scrollbar-gutter: stable both-edges; background-color: var(--doc-bg)"
              >
                <docx-editor-horizontal-ruler />
              </div>
            }
            <docx-editor-font-notice />
          }
          <div
            data-testid="docx-editor-workspace"
            style="position: relative; display: flex; flex: 1; min-height: 0; min-width: 0"
          >
            <docx-editor-viewport
              style="flex: 1; min-height: 0; min-width: 0; overflow-anchor: none"
            >
              @if (chrome() && navigation(); as pane) {
                <docx-editor-navigation
                  [t]="pane.t"
                  [toggle]="pane.toggle ?? true"
                  [searchHighlight]="pane.searchHighlight ?? 'all'"
                  [findShortcut]="pane.findShortcut ?? true"
                  [goToShortcut]="pane.goToShortcut ?? true"
                  [paneWidth]="pane.paneWidth"
                  [defaultOpen]="pane.defaultOpen"
                  [defaultTab]="pane.defaultTab"
                  [open]="pane.open"
                  [tab]="pane.tab"
                  (openChange)="pane.onOpenChange?.($event)"
                  (tabChange)="pane.onTabChange?.($event)"
                />
              }
              @if (textBlocks(); as blocksPane) {
                <docx-editor-text-blocks
                  [blocks]="blocksPane.blocks"
                  [title]="blocksPane.title"
                  [t]="blocksPane.t"
                  [toggle]="blocksPane.toggle ?? true"
                  [searchable]="blocksPane.searchable ?? true"
                  [side]="blocksPane.side ?? 'end'"
                  [paneWidth]="blocksPane.paneWidth"
                  [defaultOpen]="blocksPane.defaultOpen"
                  [open]="blocksPane.open"
                  [insertModeToggle]="blocksPane.insertModeToggle ?? true"
                  [defaultInsertMode]="blocksPane.defaultInsertMode"
                  [insertMode]="blocksPane.insertMode"
                  [textBoxStyle]="paneTextBoxStyle()"
                  [textBoxStyleControls]="blocksPane.textBoxStyleControls ?? false"
                  (textBoxStyleChange)="onPaneTextBoxStyle(blocksPane, $event)"
                  (openChange)="blocksPane.onOpenChange?.($event)"
                  (insertModeChange)="blocksPane.onInsertModeChange?.($event)"
                  [creatable]="blocksPane.creatable ?? false"
                  (insert)="onPaneTextBlockInsert(blocksPane, $event)"
                  (blockCreate)="onPaneTextBlockCreate(blocksPane, $event)"
                />
              }
              @if (chrome()) {
                <docx-editor-header-footer-chrome />
                <docx-editor-notes-chrome />
              }
              <docx-editor-content />
              @if (chrome() && rulers()) {
                <!-- The inline start of the chrome direction: the right edge in a right-to-left
                     interface. -->
                <div
                  style="position: absolute; top: 40px; inset-inline-start: 0; z-index: 10; pointer-events: none"
                  [attr.dir]="chromeDir() ?? null"
                >
                  <docx-editor-vertical-ruler />
                </div>
              }
              @if (packagedContextMenu(); as panel) {
                <div
                  docxEditorContextMenu
                  [preset]="panel.preset ?? true"
                  [disabled]="panel.disabled ?? false"
                  [t]="panel.t"
                  [className]="panel.className"
                  [splitCellHandler]="panel.splitCellHandler"
                  (openChange)="panel.onOpenChange?.($event)"
                ></div>
              }
            </docx-editor-viewport>
            <docx-editor-page-number />
            @if (chrome()) {
              <docx-editor-loading overlay [indicator]="loadingIndicator()?.template" />
            }
          </div>
          <!-- A modal, so it shows with or without chrome: a refused open leaves blank pages. -->
          @if (openFailureDialog(); as dialog) {
            <docx-editor-open-failure
              [title]="dialog.title"
              [message]="dialog.message"
              [showCode]="dialog.showCode ?? true"
              [closeLabel]="dialog.closeLabel"
              [showClose]="dialog.showClose ?? true"
              [actions]="openFailureActions()?.template ?? dialog.actions"
              [content]="dialog.content"
              [className]="dialog.className"
              [styles]="dialog.styles"
              [t]="dialog.t"
              (dismiss)="dialog.onDismiss?.($event)"
            />
          }
        </ng-container>
      }
    </div>
  `,
})
export class DocxEditorComponent {
  /**
   * The DOCX bytes to show. A new value opens the new document in the same engine with
   * `load()`. The engine does not copy the bytes, so do not change them after you pass them.
   * `null` destroys the engine and its document.
   */
  readonly document = input<DocxEditorDocument | null | undefined>(undefined);

  /**
   * Show the editor chrome: the formatting toolbar above the pages, the bar on an open header or
   * footer, and the note chrome. `false` shows only the pages. Compose `fieldset[docxEditorToolbar]` yourself for another
   * arrangement.
   */
  readonly chrome = input(true, { transform: booleanAttribute });

  /**
   * The document title in the title bar above the menu bar. It shows only with `chrome`. The
   * reader can edit it, and each edit emits `titleChange`, so `[(title)]` keeps it in a host
   * signal. File > Save uses it as the file name, unless `menu` gives a `fileName`.
   */
  readonly title: ModelSignal<string | undefined> = model<string | undefined>(undefined);

  /**
   * The menu bar above the toolbar. It shows only with `chrome`. `false` removes it. An object
   * sets the options of `div[docxEditorMenu]`.
   */
  readonly menu: InputSignalWithTransform<
    DocxEditorMenuOptions | null,
    boolean | string | DocxEditorMenuOptions | null | undefined
  > = input(partOption<DocxEditorMenuOptions>(true), {
    transform: partOption<DocxEditorMenuOptions>,
  });

  /**
   * The menu that a right-click on the pages opens, with or without `chrome`. `false` removes
   * it, and a right-click shows the browser's menu. An object sets the options of
   * `div[docxEditorContextMenu]`. A `contextMenu` entry of the popup registry replaces this menu.
   */
  readonly contextMenu: InputSignalWithTransform<
    DocxEditorContextMenuOptions | null,
    boolean | string | DocxEditorContextMenuOptions | null | undefined
  > = input(partOption<DocxEditorContextMenuOptions>(true), {
    transform: partOption<DocxEditorContextMenuOptions>,
  });

  /**
   * The navigation pane beside the pages: the headings, Find, and Go to. It shows only with
   * `chrome`. While focus is in this editor, Ctrl+F (Cmd+F on macOS) opens its Find tab. `false`
   * removes it, and the browser keeps Ctrl+F. An object sets the options of
   * `<docx-editor-navigation>`, such as `{ findShortcut: false }`.
   */
  readonly navigation: InputSignalWithTransform<
    DocxEditorNavigationOptions | null,
    boolean | string | DocxEditorNavigationOptions | null | undefined
  > = input(partOption<DocxEditorNavigationOptions>(true), {
    transform: partOption<DocxEditorNavigationOptions>,
  });

  /**
   * Host-supplied text blocks in a pane beside the pages. The user drags a card onto a page, or
   * clicks it to insert at the caret. It shows with or without `chrome`. An array shows the pane
   * with its defaults, an object sets the options of `<docx-editor-text-blocks>`, and `false` or
   * `null` removes it. A new array updates the cards and keeps the engine.
   */
  readonly textBlocks: InputSignalWithTransform<
    DocxEditorTextBlocksOptions | null,
    readonly DocxTextBlock[] | DocxEditorTextBlocksOptions | false | null | undefined
  > = input(null, { transform: textBlocksOption });

  /**
   * The popups that the editor hosts, by id. Each entry replaces the same entry of a provided
   * `DOCX_EDITOR_POPUPS` and of the packaged defaults: the hyperlink popup, the equation popup,
   * and the content control inspector. `false` turns a popup off. A `contextMenu` entry replaces the packaged context menu,
   * and the `contextMenu` input then has no effect.
   */
  readonly popups: InputSignal<DocxEditorPopups | undefined> = input<DocxEditorPopups | undefined>(
    undefined
  );

  /**
   * Show the packaged hyperlink popup. `false` removes it, and the link controls are disabled
   * until a host registers its own link UI. A `hyperlink` entry of `popups` or of a provided
   * `DOCX_EDITOR_POPUPS` wins over this input.
   */
  readonly hyperlinkPopup: InputSignalWithTransform<boolean, unknown> = input(true, {
    transform: booleanAttribute,
  });

  private readonly providedPopups = inject(DOCX_EDITOR_POPUPS, { optional: true });

  /**
   * The registry of the root: the packaged defaults under the provided and the own entries.
   *
   * @internal
   */
  protected readonly packagedPopups: Signal<DocxEditorPopups> = computed(() => {
    const own = this.popups();
    const isSet = (id: keyof DocxEditorPopups): boolean =>
      own?.[id] !== undefined || this.providedPopups?.[id] !== undefined;
    const defaults: DocxEditorPopups = {};
    if (!isSet('hyperlink')) {
      defaults.hyperlink = this.hyperlinkPopup() ? DocxEditorHyperlinkComponent : false;
    }
    if (!isSet('equation')) defaults.equation = DocxEditorEquationComponent;
    if (!isSet('contentControl')) defaults.contentControl = DocxEditorContentControlComponent;
    return own ? { ...defaults, ...own } : defaults;
  });

  /**
   * The options of the packaged context menu, or `null` when a `contextMenu` popup entry
   * replaces it or the `contextMenu` input removes it.
   *
   * @internal
   */
  protected readonly packagedContextMenu: Signal<DocxEditorContextMenuOptions | null> = computed(
    () =>
      this.popups()?.contextMenu !== undefined || this.providedPopups?.contextMenu !== undefined
        ? null
        : this.contextMenu()
  );

  /**
   * The horizontal ruler above the pages and the vertical ruler beside them. They show only with
   * `chrome`. `false` removes them. Compose `<docx-editor-horizontal-ruler>` and
   * `<docx-editor-vertical-ruler>` yourself for another unit or arrangement.
   */
  readonly rulers: InputSignalWithTransform<boolean, unknown> = input(true, {
    transform: booleanAttribute,
  });

  /**
   * The dialog that explains a file the engine refused to open, with or without `chrome`. A
   * refused open leaves the pages blank, so without it the reader sees nothing. `false` removes
   * it, for a host that reports the failure itself through `injectOpenFailure`. An object sets
   * the options of `<docx-editor-open-failure>`. For your own buttons, put an
   * `<ng-template docxOpenFailureActions>` inside the element.
   */
  readonly openFailureDialog: InputSignalWithTransform<
    DocxEditorOpenFailureOptions | null,
    boolean | string | DocxEditorOpenFailureOptions | null | undefined
  > = input(partOption<DocxEditorOpenFailureOptions>(true), {
    alias: 'openFailure',
    transform: partOption<DocxEditorOpenFailureOptions>,
  });

  /** The host editing mode. A change applies to the open document without a reload. */
  readonly mode = input<DocxEditorMode>('edit');

  /** The color theme of the chrome. `'system'` follows the operating system. */
  readonly colorMode = input<DocxEditorColorMode>('light');

  /**
   * The translation catalog of the chrome. Missing keys fall back to an outer
   * `docxEditorI18n` provider, then to Portuguese (Brazil), then to English.
   */
  readonly i18n: InputSignal<Translations | undefined> = input<Translations | undefined>(undefined);

  /** Labels that the engine paints. Defaults to the active translations. */
  readonly translate = input<DocxEditorTranslate | undefined>(undefined);

  /**
   * The BCP-47 locale for date input and labels that the engine makes. Defaults to the language
   * of the catalog, which is `pt-BR` without `i18n`.
   */
  readonly locale = input<string | undefined>(undefined);

  /** The author of later comments, replies, and tracked changes. */
  readonly author = input<string | undefined>(undefined);

  /** The zoom factor, where `1` is 100 percent. A change applies without a reload. */
  readonly zoom = input<number | undefined>(undefined);

  /** A fixed zoom, or a zoom that fits the page or its width to the viewport. */
  readonly zoomMode = input<ZoomMode | 'auto' | undefined>(undefined);

  /** How the reader edits saved field results. Read once, when the engine is created. */
  readonly fieldResults = input<FieldResultsMode | undefined>(undefined);

  /** Relaxes content-control locks. Read once, when the engine is created. */
  readonly contentLockPolicy = input<ContentLockPolicy | undefined>(undefined);

  /** How the caret moves through a locked inline control. Read once, at creation. */
  readonly lockedControlNavigation = input<LockedControlNavigation | undefined>(undefined);

  /** Font sources. A new value replaces the fonts in place, so edits and history stay. */
  readonly fonts = input<DocxEditorFonts | undefined>(undefined);

  /** Font shaping limits. A changed `maxFontBytes` creates a new engine. */
  readonly fontShaping = input<FontShapingOptions | undefined>(undefined);

  /** Engine modules, such as the review module. A new array creates a new engine. */
  readonly modules = input<readonly EditorModule[] | undefined>(undefined);

  /** The decoder for raster images. A new port creates a new engine. */
  readonly imageDecodePort = input<ImageDecodePort | undefined>(undefined);

  /**
   * The viewer's revision markup: how insertions, deletions, moves, and format changes look.
   * The settings stay local to the viewer and do not go into the file. With a value, the input
   * controls the settings: a change from the Track changes options dialog emits
   * `revisionMarkupChange`, and the input then applies again. Set the input from the output to
   * keep the change. Omitted, the engine keeps the settings itself.
   */
  readonly revisionMarkup = input<RevisionMarkupOptions | undefined>(undefined);

  /**
   * The first review display. A markup display needs a review module in `modules`. Read once,
   * when the engine is created. The viewer then changes the display from the Review menu.
   */
  readonly reviewDisplayMode = input<ReviewDisplayMode | undefined>(undefined);

  /**
   * Emits for each change that the engine commits: an edit, undo, redo, or a load.
   * This is the engine's `change` event without changes to its payload.
   */
  readonly change = output<DocumentChange>();

  /** Emits once for each engine, when it finished opening its first document. */
  readonly ready = output<Editor>();

  /** Emits the snapshot after each selection change that the engine publishes. */
  readonly selectionChange = output<EditorSnapshot>();

  /** Emits the errors that the engine publishes, such as a refused command or document. */
  readonly error = output<EditorError>();

  /** Emits when the engine refuses to open a document. */
  readonly openFailure = output<DocumentOpenFailure>();

  /** Emits when a font fails to load. The engine keeps measuring with its fallback. */
  readonly fontError = output<EditorFontError>();

  /**
   * Emits the resolved revision markup when the engine's settings change, for example from the
   * Track changes options dialog. The `revisionMarkup` input does not emit it.
   */
  readonly revisionMarkupChange = output<ResolvedRevisionMarkup>();

  /**
   * Emits after a text block is inserted or refused: from a card of the `textBlocks` pane, or
   * from `insertTextBlock` and `insertTextBlockAtPoint`.
   */
  readonly textBlockInsert = output<DocxTextBlockInsertEvent>();

  /** Emits each block that the user creates in the `textBlocks` pane, for the host to store. */
  readonly textBlockCreate = output<DocxTextBlock>();

  private readonly zone = inject(NgZone);
  private readonly root = viewChild(DocxEditorRootDirective);

  /**
   * A `docxLoadingIndicator` template inside `<docx-editor>`: your own indicator in place of
   * the packaged spinner. It shows only with `chrome`.
   *
   * @internal
   */
  protected readonly loadingIndicator: Signal<DocxLoadingIndicatorDirective | undefined> =
    contentChild(DocxLoadingIndicatorDirective);

  /**
   * A `docxOpenFailureActions` template inside `<docx-editor>`: your own buttons in the
   * open-failure dialog. It replaces `actions` of the `openFailure` input.
   *
   * @internal
   */
  protected readonly openFailureActions: Signal<DocxOpenFailureActionsDirective | undefined> =
    contentChild(DocxOpenFailureActionsDirective);

  /**
   * A `docxTitleBarLeft` template inside `<docx-editor>`: custom content before the title and
   * menu bar while `chrome` is `true`.
   *
   * @internal
   */
  protected readonly titleBarLeft: Signal<DocxTitleBarLeftDirective | undefined> =
    contentChild(DocxTitleBarLeftDirective);

  /**
   * A `docxTitleBarRight` template inside `<docx-editor>`: custom content after the title and
   * menu bar while `chrome` is `true`.
   *
   * @internal
   */
  protected readonly titleBarRight: Signal<DocxTitleBarRightDirective | undefined> = contentChild(
    DocxTitleBarRightDirective
  );

  /** @internal */
  protected readonly chromeDir: Signal<DocxEditorDirection | undefined> = injectChromeDir();
  /** @internal */
  protected readonly t: Signal<TFunction>;
  /** @internal */
  protected readonly dark = computed(() => this.root()?.context.dark() ?? false);

  constructor() {
    const i18n = inject(DocxEditorI18n, { self: true });
    i18n.use(() => this.i18n());
    this.t = i18n.t;
    effect(() => {
      if (!this.chrome() && this.loadingIndicator()) warnLoadingIndicatorWithoutChrome();
    });
    effect(() => {
      if (this.openFailureActions()) warnOpenFailureActions(this.openFailureDialog());
    });
  }

  /** @internal */
  protected onTitleInput(event: Event): void {
    this.title.set((event.target as HTMLInputElement).value);
  }

  /** The engine instance, or `null` before it exists and after `document` is `null`. */
  getEditor(): DocxEditorInstance | null {
    return this.root()?.context.editor() ?? null;
  }

  /**
   * Open another document in the same engine. The `document` input does not change, so a later
   * change of the input opens that value. Does nothing before the engine exists.
   */
  load(document: DocumentSource): void {
    const editor = this.getEditor();
    if (editor) this.zone.runOutsideAngular(() => editor.load(document));
  }

  /**
   * Serializes the current document to DOCX bytes.
   *
   * Rejects when no document is loaded, or when the engine refuses the save, for example
   * because a form field holds a value that its format does not accept.
   */
  save(): Promise<ArrayBuffer> {
    const editor = this.getEditor();
    if (!editor) return Promise.reject(new Error('docx-editor: no document is loaded.'));
    return this.zone.runOutsideAngular(() => editor.save());
  }

  /** Move the keyboard focus to the pages. */
  focus(): void {
    const editor = this.getEditor();
    if (editor) this.zone.runOutsideAngular(() => editor.focus());
  }

  /** Run an engine command. Before the engine exists, the result is a `notFound` refusal. */
  exec(command: EditorCommand, options?: EditorExecOptions): ExecResult {
    const editor = this.getEditor();
    if (!editor) return { ok: false, code: 'notFound', reason: 'no editor is mounted' };
    return this.zone.runOutsideAngular(() => editor.exec(command, options));
  }

  /** The engine snapshot. Before the engine exists, the empty loading snapshot. */
  snapshot(options?: { scope?: EditorScope }): EditorSnapshot {
    return this.getEditor()?.snapshot(options) ?? LOADING_SNAPSHOT;
  }

  /** A handle on the open document, or `null` before the engine exists. */
  getDocumentHandle(): DocumentHandle | null {
    return this.getEditor()?.getDocumentHandle() ?? null;
  }

  /**
   * Insert a text block at the current selection, and emit `textBlockInsert`. `'text'` (default)
   * inserts only the plain text; `'textbox'` inserts a floating text box with the text, styled by
   * the `boxStyle` of the block over the pane default: the `textBoxStyle` of the `textBlocks`
   * options, or the last pick in the pane style controls.
   */
  insertTextBlock(
    block: DocxTextBlock,
    mode: DocxTextBlockInsertMode = 'text'
  ): DocxTextBlockInsertResult {
    const editor = this.getEditor();
    const result: DocxTextBlockInsertResult = editor
      ? this.zone.runOutsideAngular(() =>
          insertDocxTextBlock(editor, block, mode, this.paneTextBoxStyle())
        )
      : NO_EDITOR;
    this.textBlockInsert.emit({ block, mode, result });
    return result;
  }

  /**
   * Insert a text block at client pixels `(clientX, clientY)`, and emit `textBlockInsert`. An
   * invalid target or a refusal changes neither the document nor the selection.
   */
  insertTextBlockAtPoint(
    block: DocxTextBlock,
    clientX: number,
    clientY: number,
    mode: DocxTextBlockInsertMode = 'text'
  ): DocxTextBlockInsertResult {
    const editor = this.getEditor();
    const host = editor ? editorHostDocument(editor) : null;
    const result: DocxTextBlockInsertResult = editor
      ? this.zone.runOutsideAngular(() =>
          insertDocxTextBlockAtPoint(
            editor,
            block,
            clientX,
            clientY,
            host,
            mode,
            this.paneTextBoxStyle()
          )
        )
      : NO_EDITOR;
    this.textBlockInsert.emit({ block, mode, result, point: { x: clientX, y: clientY } });
    return result;
  }

  /**
   * Read the selected text as a new `DocxTextBlock` with a new `id`, for the host to store and
   * pass back through `textBlocks`. Returns `null` for a collapsed selection or before the
   * engine exists. The block has plain `text` only, without `html`: the public editor contract
   * gives no HTML form of the selection, so the capture does not keep the formatting.
   */
  captureTextBlockFromSelection(
    name: string,
    options?: Pick<DocxTextBlock, 'category' | 'description'>
  ): DocxTextBlock | null {
    const editor = this.getEditor();
    return editor ? textBlockFromSelection(editor, name, options) : null;
  }

  /** @internal */
  /** The pane default style of new text boxes: the option, or the last pick in the pane. */
  protected readonly paneTextBoxStyle: WritableSignal<DocxTextBlockBoxStyle | undefined> =
    linkedSignal(() => this.textBlocks()?.textBoxStyle);

  /** @internal */
  protected onPaneTextBoxStyle(
    pane: DocxEditorTextBlocksOptions,
    style: DocxTextBlockBoxStyle
  ): void {
    this.paneTextBoxStyle.set(style);
    pane.onTextBoxStyleChange?.(style);
  }

  protected onPaneTextBlockInsert(
    pane: DocxEditorTextBlocksOptions,
    event: DocxTextBlockInsertEvent
  ): void {
    pane.onInsert?.(event);
    this.textBlockInsert.emit(event);
  }

  /** @internal */
  protected onPaneTextBlockCreate(pane: DocxEditorTextBlocksOptions, block: DocxTextBlock): void {
    pane.onBlockCreate?.(block);
    this.textBlockCreate.emit(block);
  }
}

const NO_EDITOR: DocxTextBlockInsertResult = { ok: false, reason: 'no editor is mounted' };
