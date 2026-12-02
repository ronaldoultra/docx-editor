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
  untracked,
  viewChild,
  type InputSignal,
  type InputSignalWithTransform,
  type ModelSignal,
  type Signal,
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
import { DocxEditorNotesChromeComponent } from './notes/notes-chrome.component';
import {
  DocxEditorOpenFailureComponent,
  DocxOpenFailureActionsDirective,
  warnOpenFailureActions,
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
import { DOCX_EDITOR_STYLES } from './docx-editor.styles';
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
  textBlocksOption,
  type DocxEditorTextBlocksOptions,
} from './text-blocks/text-blocks.component';
import { DocxEditorSidePanesComponent } from './docx-editor-side-panes.component';
import { keywordsOption, type DocxEditorKeywordsOptions } from './keywords/keywords-pane-options';
import {
  brandOption,
  type DocxEditorBrandInput,
  type DocxEditorBrandOptions,
} from './brand/brand-options';
import type { DocxBrandApplyEvent } from './brand/brand-state';
import { DocxTitleBarLeftDirective, DocxTitleBarRightDirective } from './title-bar-slots.directive';
import {
  snapOption,
  type DocxEditorResolvedSnapOptions,
  type DocxEditorSnapInput,
} from './snap/snap-options';
import { DocxEditorToolbarComponent } from './toolbar/toolbar.component';
import {
  PACKAGED_UNSUPPORTED_REGISTRY,
  UnsupportedElementRegistry,
} from './unsupported/unsupported-element-registry';
import { DocxEditorViewportComponent } from './viewport.component';
import type { DocxEditorOpenFailureOptions } from './open-failure/open-failure-options';

export type { DocxEditorOpenFailureOptions } from './open-failure/open-failure-options';
import type { DocxReportOptions } from './report/report-filler';
import { DocxReportOpenFailureSource } from './report/report-open-failure';
import {
  injectReportFill,
  type DocxReportFailure,
  type DocxReportFilledEvent,
} from './report/report-fill';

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
    DocxEditorSidePanesComponent,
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
    DocxReportOpenFailureSource,
  ],
  // The wrapper below carries the scope class, so the parts inside do not add it again.
  viewProviders: [{ provide: DOCX_EDITOR_SCOPED, useValue: true }],
  styles: DOCX_EDITOR_STYLES,
  template: `
    <div
      class="docx-editor docx-ng-frame"
      data-testid="docx-editor"
      [class.dark]="dark()"
      [attr.dir]="chromeDir() ?? null"
    >
      @if (openDocument() !== null) {
        <ng-container
          docxEditorRoot
          [document]="openDocument() ?? undefined"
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
          [snap]="snap() ?? false"
          [brand]="brand()"
          (brandApply)="brandApply.emit($event)"
          (brandActiveChange)="brandActiveChange.emit($event)"
          (ready)="ready.emit($event)"
          (change)="change.emit($event)"
          (selectionChange)="selectionChange.emit($event)"
          (error)="error.emit($event)"
          (openFailure)="openFailure.emit($event)"
          (fontError)="fontError.emit($event)"
          (revisionMarkupChange)="revisionMarkupChange.emit($event)"
        >
          @if (chrome()) {
            <div data-testid="docx-editor-chrome-band" class="docx-ng-chrome-band">
              <div class="docx-ng-title-bar">
                @if (titleBarLeft(); as left) {
                  <ng-container [ngTemplateOutlet]="left.template" />
                }
                <div class="docx-ng-title-row">
                  <input
                    type="text"
                    data-testid="docx-editor-title"
                    class="docx-ng-title-input"
                    [attr.aria-label]="t()('titleBar.documentNameAriaLabel')"
                    [placeholder]="t()('titleBar.untitled')"
                    [value]="title() ?? ''"
                    (input)="onTitleInput($event)"
                  />
                  @if (menu(); as bar) {
                    <div
                      docxEditorMenu
                      class="docx-ng-menu-bar"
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
            @if (showRulers()) {
              <div data-testid="docx-editor-ruler-row" class="docx-ng-ruler-row">
                <docx-editor-horizontal-ruler />
              </div>
            }
            <docx-editor-font-notice />
          }
          <div data-testid="docx-editor-workspace" class="docx-ng-workspace">
            <docx-editor-viewport class="docx-ng-viewport">
              <docx-editor-side-panes
                [navigation]="chrome() ? navigation() : null"
                [textBlocks]="textBlocks()"
                [keywords]="keywords()"
                [textBoxStyle]="paneTextBoxStyle()"
                (textBoxStyleChange)="paneTextBoxStyle.set($event)"
                (textBlockInsert)="textBlockInsert.emit($event)"
                (textBlockCreate)="textBlockCreate.emit($event)"
              />
              @if (chrome()) {
                <docx-editor-header-footer-chrome />
                <docx-editor-notes-chrome />
              }
              <docx-editor-content />
              @if (chrome() && showRulers()) {
                <!-- The inline start of the chrome direction: the right edge in a right-to-left
                     interface. -->
                <div class="docx-ng-vertical-ruler" [attr.dir]="chromeDir() ?? null">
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
              <docx-editor-loading
                overlay
                [when]="report.pending()"
                [indicator]="loadingIndicator()?.template"
              />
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
   * A report template (DOCX bytes) to fill with `reportData`. While it is set, the component
   * ignores `document`. A new reference of a report input aborts the running fill and fills
   * again, and the new report replaces the open one with its edits and undo history.
   */
  readonly template = input<DocxEditorDocument | null | undefined>(undefined);
  /** The data object of the report. Until it is set, the component shows its loading state. */
  readonly reportData = input<unknown>(undefined);
  /** The template schema, as parsed JSON. */
  readonly reportSchema = input<unknown>(undefined);
  /** The fill options, such as `strict` or `locale`. */
  readonly reportOptions = input<DocxReportOptions | undefined>(undefined);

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
   * Snapping and alignment guides while you move a floating box or drop a text block. `false`
   * turns them off. `true` or no value uses the defaults: lines, objects, page, and the drawing
   * grid on, the column grid off, and a 6 px distance. An object sets the fields that it has.
   * Hold Alt during a drag to place the box without a snap.
   */
  readonly snap: InputSignalWithTransform<
    DocxEditorResolvedSnapOptions | null,
    DocxEditorSnapInput
  > = input(snapOption(undefined), { transform: snapOption });

  /**
   * The keywords pane beside the pages, which Insert > Keywords and the Keywords toolbar button
   * open. `true` (the default) shows it with its defaults, an object sets the options of
   * `<docx-editor-keywords>`, and `false` removes it and disables the control.
   */
  readonly keywords: InputSignalWithTransform<
    DocxEditorKeywordsOptions | null,
    boolean | string | DocxEditorKeywordsOptions | null | undefined
  > = input(keywordsOption(true), { transform: keywordsOption });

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
   * `chrome`, and only after the reader turns them on with Review > Show rulers (the
   * `review.rulers` slot). They start hidden. `false` removes them. Compose `<docx-editor-horizontal-ruler>` and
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

  /**
   * The client brand standards: one brand, a list, `DocxEditorBrandOptions`, or `false`. The
   * active brand applies to an opened document by the `apply` policy, and a change of the
   * active brand applies it as one undo step. With `picker: true` and two or more brands, the
   * toolbar shows a brand control.
   */
  readonly brand: InputSignalWithTransform<DocxEditorBrandOptions | null, DocxEditorBrandInput> =
    input<DocxEditorBrandOptions | null, DocxEditorBrandInput>(null, { transform: brandOption });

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

  /** Emits after each brand apply by a command, and after a refused open-time apply. */
  readonly brandApply = output<DocxBrandApplyEvent>();

  /** Emits the brand id that the user picks in the brand control, or `null` for **None**. */
  readonly brandActiveChange = output<string | null>();

  /** Emits after a report fill opened, with the fill warnings. */
  readonly reportFilled = output<DocxReportFilledEvent>();

  /** Emits the typed rejection of a refused report fill. */
  readonly reportFailed = output<DocxReportFailure>();

  /** @internal */
  protected readonly report = injectReportFill(this);
  /** The bytes that the root opens: the filled report while `template` is set. @internal */
  protected readonly openDocument = computed(() =>
    this.report.active() ? this.report.document() : this.document()
  );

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
  /**
   * Whether the rulers show: the `rulers` input allows them, and the engine's `showRulers` view
   * state, which `review.rulers` toggles, turns them on.
   *
   * @internal
   */
  protected readonly showRulers: Signal<boolean> = computed(() => {
    if (!this.rulers()) return false;
    const context = this.root()?.context;
    if (!context) return false;
    context.revision();
    const editor = context.editor();
    return editor ? untracked(() => editor.snapshot().showRulers === true) : false;
  });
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

  /**
   * Apply the brand with `id` from the `brand` input, or remove the brand content with `null`,
   * as one undo step, and emit `brandApply`. An unknown id returns a `notFound` refusal.
   */
  applyBrand(id: string | null): ExecResult {
    return (
      this.root()?.applyBrand(id) ?? { ok: false, code: 'notFound', reason: 'no editor is mounted' }
    );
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
}

const NO_EDITOR: DocxTextBlockInsertResult = { ok: false, reason: 'no editor is mounted' };
