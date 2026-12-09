// `<docx-report-designer>`: authors a report template and its schema (`report-template-designer`
// design D9). Design view is one `<docx-editor mode="edit">` (`report-designer-editor-parity`
// design D1), so the designer has every editing feature of the text editor: the menu bar, the
// toolbar, the context menu, the rulers, the header and footer chrome, and the packaged popups.
// The **Fields** pane goes in the `docxWorkspaceStart` slot and the other panes in
// `docxWorkspaceEnd`. The panes, the inspector, and the preview build on the designer state.
//
// The **Design** / **Preview** switch (design D4 and D5): the mode bar goes in the title bar of the
// editor that shows, next to the menu bar. In preview, the design editor stays in the DOM with
// `hidden` and `inert`, so its caret and undo history stay, and a second `<docx-editor mode="view">` opens the filled bytes.
// Only the **Problems** pane shows, in the end slot of the preview editor, with the fill warnings.
// Return to design view destroys the preview editor, shows the design editor again, and focuses it.
//
// The **Grid** toggle (`report-designer-snap-grid` design D4) is a row of the Format menu, and it is
// off by default. While it is on, design view paints the column grid, and the design editor snaps
// to that same grid.

import {
  ChangeDetectionStrategy,
  Component,
  DestroyRef,
  ElementRef,
  Injector,
  NgZone,
  ViewEncapsulation,
  afterNextRender,
  booleanAttribute,
  computed,
  inject,
  input,
  model,
  output,
  viewChild,
  type InputSignal,
  type InputSignalWithTransform,
  type ModelSignal,
  type OutputEmitterRef,
  type Signal,
} from '@angular/core';
import type {
  DocumentChange,
  DocumentOpenFailure,
  Editor,
  EditorError,
  EditorFontError,
  EditorSnapshot,
  ZoomMode,
} from '@docx-editor.dev/core/contracts/editor';
import {
  blankDocumentBytes,
  tableChromeIconPaths,
  type ContentLockPolicy,
  type EditorModule,
  type FieldResultsMode,
  type FontShapingOptions,
  type ImageDecodePort,
  type LockedControlNavigation,
  type ResolvedRevisionMarkup,
  type ReviewDisplayMode,
  type RevisionMarkupOptions,
} from '@docx-editor.dev/core/editor';
import { NgTemplateOutlet } from '@angular/common';
import type { TFunction, Translations } from '@docx-editor.dev/core/i18n';
import type { DocxEditorBrandInput } from '../brand/brand-options';
import type { DocxBrandApplyEvent } from '../brand/brand-state';
import type { DocxEditorColorMode } from '../color-mode';
import { DOCX_EDITOR_SCOPED } from '../context';
import {
  DocxEditorComponent,
  type DocxEditorContextMenuOptions,
  type DocxEditorMenuOptions,
  type DocxEditorNavigationOptions,
  type DocxEditorOpenFailureOptions,
} from '../docx-editor.component';
import { DocxEditorI18n, injectChromeDir } from '../i18n';
import type { DocxEditorKeywordsOptions } from '../keywords/keywords-pane-options';
import type { DocxEditorPopups } from '../popups/popup-config';
import type { DocxEditorFonts, DocxEditorTranslate } from '../root.directive';
import { DocxMenuRowsDirective } from '../menu/menu-host-rows';
import { DocxMenuRowComponent, DocxMenuSeparatorComponent } from '../menu/menu-row.component';
import type { DocxEditorSnapInput } from '../snap/snap-options';
import type { DocxTextBlock, DocxTextBlockInsertEvent } from '../text-blocks/text-block-insert';
import type { DocxEditorTextBlocksOptions } from '../text-blocks/text-blocks.component';
import { DocxTitleBarRightDirective } from '../title-bar-slots.directive';
import {
  DocxWorkspaceEndDirective,
  DocxWorkspaceStartDirective,
} from '../workspace-slots.directive';
import type { DocxReportFieldDropMode } from './field-drop';
import { DocxReportFieldsPaneComponent } from './fields-pane.component';
import { DocxReportMarkerInspectorComponent } from './marker-inspector.component';
import { DocxReportProblemsPaneComponent } from './problems-pane.component';
import { DocxReportStructurePaneComponent } from './structure-pane.component';
import { ReportDesignerPreview, type DocxReportDesignerView } from './report-designer-preview';
import { ReportDesignerState, type DocxReportTemplateChange } from './report-designer-state';
import { REPORT_DESIGNER_STYLES } from './report-designer.styles';

/**
 * The template bytes that `<docx-report-designer>` accepts.
 *
 * @public
 */
export type DocxReportDesignerTemplate = ArrayBuffer | Uint8Array;

/**
 * A report template designer. It opens the `template` input, or a blank document, in design
 * view: each `dx:` marker shows its kind and path, and each row band shows a bracket. `save()`
 * returns the template bytes and the schema, and `templateChange` emits them.
 *
 * The engine runs outside the Angular zone when zone.js is present. The template engine
 * (`@docx-editor.dev/core/template`) loads when the designer is created.
 *
 * @example
 * ```html
 * <docx-report-designer
 *   [template]="bytes()"
 *   [schema]="schema()"
 *   [sampleData]="sample()"
 *   (templateChange)="store($event)"
 * />
 * ```
 *
 * @public
 */
@Component({
  selector: 'docx-report-designer',
  changeDetection: ChangeDetectionStrategy.OnPush,
  encapsulation: ViewEncapsulation.None,
  imports: [
    NgTemplateOutlet,
    DocxEditorComponent,
    DocxTitleBarRightDirective,
    DocxWorkspaceStartDirective,
    DocxWorkspaceEndDirective,
    DocxReportFieldsPaneComponent,
    DocxReportStructurePaneComponent,
    DocxReportMarkerInspectorComponent,
    DocxReportProblemsPaneComponent,
    DocxMenuRowsDirective,
    DocxMenuRowComponent,
    DocxMenuSeparatorComponent,
  ],
  providers: [DocxEditorI18n],
  viewProviders: [{ provide: DOCX_EDITOR_SCOPED, useValue: true }],
  styles: REPORT_DESIGNER_STYLES,
  template: `
    <div
      #frame
      class="docx-report-designer-frame"
      data-testid="docx-report-designer"
      [attr.dir]="chromeDir() ?? null"
    >
      <!-- The mode bar goes in the title bar of the editor that shows, next to the menu bar. -->
      <ng-template #modebar>
        <div class="docx-report-designer-modebar" data-testid="docx-report-designer-modebar">
          <div
            class="docx-report-designer-switch"
            role="group"
            [attr.aria-label]="t()('report.toolbar.preview')"
          >
            <button
              #designButton
              type="button"
              class="docx-report-designer-switch__button"
              data-testid="docx-report-designer-design"
              [attr.aria-keyshortcuts]="toggleKeys"
              [attr.title]="t()('report.preview.toggle', { shortcut: toggleLabel })"
              [attr.aria-pressed]="view() === 'design'"
              (click)="showDesign()"
            >
              {{ t()('report.preview.design') }}
            </button>
            <button
              #previewButton
              type="button"
              class="docx-report-designer-switch__button"
              data-testid="docx-report-designer-preview-switch"
              [attr.aria-keyshortcuts]="toggleKeys"
              [attr.title]="t()('report.preview.toggle', { shortcut: toggleLabel })"
              [attr.aria-pressed]="view() === 'preview'"
              [attr.aria-busy]="preview.pending() ? true : null"
              [disabled]="preview.pending()"
              (click)="showPreview()"
            >
              {{ t()('report.preview.preview') }}
            </button>
          </div>
          <p
            class="docx-report-designer-status"
            role="status"
            data-testid="docx-report-designer-status"
          >
            @if (preview.pending()) {
              {{ t()('report.preview.loading') }}
            } @else if (view() === 'preview') {
              {{ t()('report.preview.readOnly') }}
              @if (noSampleData()) {
                {{ t()('report.preview.noSampleData') }}
              }
            }
          </p>
          @if (preview.pending()) {
            <button
              type="button"
              class="docx-report-designer-switch__button"
              data-testid="docx-report-designer-cancel"
              (click)="preview.cancel()"
            >
              {{ t()('report.preview.cancel') }}
            </button>
          }
          @if (preview.failure(); as failure) {
            <p
              class="docx-report-designer-failure"
              role="alert"
              data-testid="docx-report-designer-failure"
              [attr.data-code]="failure.code"
            >
              {{ t()('report.preview.failed', { reason: failure.code }) }}
            </p>
          }
        </div>
      </ng-template>
      <!-- Preview hides the design editor and keeps its engine, caret, and undo history. -->
      <docx-editor
        #designEditor
        class="docx-report-designer-editor"
        [document]="document()"
        mode="edit"
        [colorMode]="colorMode()"
        [i18n]="i18n()"
        [translate]="translate()"
        [menu]="menuOptions()"
        [(title)]="title"
        [contextMenu]="contextMenu()"
        [navigation]="navigation()"
        [textBlocks]="textBlocks()"
        [snap]="state.effectiveSnap()"
        [keywords]="keywords()"
        [popups]="popups()"
        [hyperlinkPopup]="hyperlinkPopup()"
        [rulers]="rulers()"
        [openFailure]="openFailureDialog()"
        [brand]="brand()"
        [locale]="locale()"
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
        [reviewPane]="reviewPane()"
        (change)="change.emit($event)"
        (ready)="ready.emit($event)"
        (selectionChange)="selectionChange.emit($event)"
        (error)="error.emit($event)"
        (openFailure)="openFailure.emit($event)"
        (fontError)="fontError.emit($event)"
        (revisionMarkupChange)="revisionMarkupChange.emit($event)"
        (textBlockInsert)="textBlockInsert.emit($event)"
        (textBlockCreate)="textBlockCreate.emit($event)"
        (brandApply)="brandApply.emit($event)"
        (brandActiveChange)="brandActiveChange.emit($event)"
        [attr.hidden]="view() === 'preview' ? '' : null"
        [attr.inert]="view() === 'preview' ? '' : null"
      >
        <ng-template docxTitleBarRight>
          @if (view() === 'design') {
            <ng-container [ngTemplateOutlet]="modebar" />
          }
        </ng-template>
        <ng-template docxMenuRows="format" let-close>
          <div docxMenuSeparator></div>
          <button
            docxMenuRow="report.grid"
            data-testid="docx-report-designer-grid"
            [icon]="gridIcon"
            [active]="!state.snapOff() && showGrid()"
            [disabled]="state.snapOff()"
            [reason]="state.snapOff() ? t()('report.grid.snapOff') : null"
            (activate)="toggleGrid(); close()"
          >
            {{ t()('report.grid.toggle') }}
          </button>
        </ng-template>
        <ng-template docxWorkspaceStart>
          @if (view() === 'design') {
            <aside
              class="docx-report-designer-panes docx-report-designer-panes--start"
              data-testid="docx-report-designer-catalog"
              [attr.aria-label]="t()('report.panes.fields')"
            >
              <docx-report-fields-pane [state]="state" [(dropMode)]="fieldDropMode" />
            </aside>
          }
        </ng-template>
        <ng-template docxWorkspaceEnd>
          @if (view() === 'design') {
            <aside
              class="docx-report-designer-panes docx-report-designer-panes--end"
              data-testid="docx-report-designer-panes"
              [attr.aria-label]="t()('report.toolbar.group')"
            >
              <docx-report-structure-pane [state]="state" />
              <docx-report-marker-inspector [state]="state" />
              <docx-report-problems-pane [state]="state" [preview]="preview" />
            </aside>
          }
        </ng-template>
      </docx-editor>
      @if (view() === 'preview') {
        <!-- The filled report, read-only, with the same display inputs and the Problems pane. -->
        <docx-editor
          class="docx-report-designer-preview-editor"
          data-testid="docx-report-designer-preview"
          [document]="preview.bytes()"
          mode="view"
          [menu]="false"
          [title]="title()"
          [colorMode]="colorMode()"
          [i18n]="i18n()"
          [translate]="translate()"
          [locale]="locale()"
          [zoom]="zoom()"
          [fonts]="fonts()"
        >
          <ng-template docxTitleBarRight>
            <ng-container [ngTemplateOutlet]="modebar" />
          </ng-template>
          <ng-template docxWorkspaceEnd>
            <aside
              class="docx-report-designer-panes docx-report-designer-panes--end"
              data-testid="docx-report-designer-panes"
              [attr.aria-label]="t()('report.toolbar.group')"
            >
              <docx-report-problems-pane [state]="state" [preview]="preview" />
            </aside>
          </ng-template>
        </docx-editor>
      }
    </div>
  `,
})
export class DocxReportDesignerComponent {
  /**
   * The template DOCX bytes. With none, the designer opens a blank document. A new reference
   * opens the new template and drops the undo history. Do not change the bytes after you pass
   * them: the engine does not copy them.
   */
  readonly template: InputSignal<DocxReportDesignerTemplate | null | undefined> = input<
    DocxReportDesignerTemplate | null | undefined
  >(undefined);

  /**
   * The template schema, as parsed JSON. A new reference updates the fields and the problems,
   * and replaces the formats changed in the designer. The document does not change.
   */
  readonly schema: InputSignal<unknown> = input<unknown>(undefined);

  /**
   * The sample data, a plain object. A new reference updates the fields, the problems, and the
   * types that `save()` infers. The document does not change.
   */
  readonly sampleData: InputSignal<unknown> = input<unknown>(undefined);

  /**
   * The color theme of the chrome, for the design view and the preview. `'system'` follows the
   * operating system.
   */
  readonly colorMode: InputSignal<DocxEditorColorMode> = input<DocxEditorColorMode>('light');

  /** Translations over the default catalogs. */
  readonly i18n: InputSignal<Translations | undefined> = input<Translations | undefined>(undefined);

  /** The engine's label function, as `docxEditorRoot` takes it. */
  readonly translate: InputSignal<DocxEditorTranslate | undefined> = input<
    DocxEditorTranslate | undefined
  >(undefined);

  // The inputs and outputs below are the `<docx-editor>` members of the same name, passed to the
  // design editor as they are (`report-designer-editor-parity` design D3). The designer keeps
  // `document`, `mode`, `chrome`, and the report fill inputs: `report-designer-parity.spec.ts`
  // lists them with a reason.

  /** The document title in the title bar. As `title` of `<docx-editor>`. */
  readonly title: ModelSignal<string | undefined> = model<string | undefined>(undefined);

  /**
   * The menu bar. As `menu` of `<docx-editor>`. File > Save runs `save()`, so the schema comes
   * with the bytes, unless the options give a `saveHandler`.
   */
  readonly menu: InputSignal<boolean | string | DocxEditorMenuOptions | null | undefined> = input<
    boolean | string | DocxEditorMenuOptions | null | undefined
  >(true);

  /** The right-click menu on the pages. As `contextMenu` of `<docx-editor>`. */
  readonly contextMenu: InputSignal<
    boolean | string | DocxEditorContextMenuOptions | null | undefined
  > = input<boolean | string | DocxEditorContextMenuOptions | null | undefined>(true);

  /** The navigation pane. As `navigation` of `<docx-editor>`. */
  readonly navigation: InputSignal<
    boolean | string | DocxEditorNavigationOptions | null | undefined
  > = input<boolean | string | DocxEditorNavigationOptions | null | undefined>(true);

  /** Host text blocks in a pane beside the pages. As `textBlocks` of `<docx-editor>`. */
  readonly textBlocks: InputSignal<
    readonly DocxTextBlock[] | DocxEditorTextBlocksOptions | false | null | undefined
  > = input<readonly DocxTextBlock[] | DocxEditorTextBlocksOptions | false | null | undefined>(
    null
  );

  /**
   * Snapping and alignment guides. As `snap` of `<docx-editor>`. Its `columnGrid` is the grid
   * that design view shows; with none, the grid has 12 columns, a 12 pt gutter, and an 18 pt row
   * pitch. While the grid shows, the design editor snaps to it. `false` shows no grid.
   */
  readonly snap: InputSignal<DocxEditorSnapInput> = input<DocxEditorSnapInput>(undefined);

  /**
   * Show the column grid on the design pages. Format > **Grid** sets it, so you can bind it
   * two ways. The preview never shows the grid. Defaults to `false`.
   */
  readonly showGrid: ModelSignal<boolean> = model<boolean>(false);

  /**
   * Where a value entry dropped from the **Fields** pane goes: `'text'` puts the field in the
   * text flow, and `'textbox'` puts it in a new floating text box. The radio group of the pane
   * sets it, so you can bind it two ways. Defaults to `'text'`.
   */
  readonly fieldDropMode: ModelSignal<DocxReportFieldDropMode> =
    model<DocxReportFieldDropMode>('text');

  /** The keywords pane. As `keywords` of `<docx-editor>`. */
  readonly keywords: InputSignal<boolean | string | DocxEditorKeywordsOptions | null | undefined> =
    input<boolean | string | DocxEditorKeywordsOptions | null | undefined>(true);

  /** The popups that the editor hosts, by id. As `popups` of `<docx-editor>`. */
  readonly popups: InputSignal<DocxEditorPopups | undefined> = input<DocxEditorPopups | undefined>(
    undefined
  );

  /** Show the packaged hyperlink popup. As `hyperlinkPopup` of `<docx-editor>`. */
  readonly hyperlinkPopup: InputSignal<unknown> = input<unknown>(true);

  /** The horizontal and vertical rulers. As `rulers` of `<docx-editor>`. */
  readonly rulers: InputSignal<unknown> = input<unknown>(true);

  /** The dialog for a file that the engine refused. As `openFailure` of `<docx-editor>`. */
  readonly openFailureDialog: InputSignal<
    boolean | string | DocxEditorOpenFailureOptions | null | undefined
  > = input<boolean | string | DocxEditorOpenFailureOptions | null | undefined>(true, {
    alias: 'openFailure',
  });

  /** The client brand standards. As `brand` of `<docx-editor>`. */
  readonly brand: InputSignal<DocxEditorBrandInput> = input<DocxEditorBrandInput>(null);

  /** The BCP-47 locale for the labels that the engine makes. As `locale` of `<docx-editor>`. */
  readonly locale: InputSignal<string | undefined> = input<string | undefined>(undefined);

  /** The author of later comments and tracked changes. As `author` of `<docx-editor>`. */
  readonly author: InputSignal<string | undefined> = input<string | undefined>(undefined);

  /** The zoom factor, where `1` is 100 percent. As `zoom` of `<docx-editor>`. */
  readonly zoom: InputSignal<number | undefined> = input<number | undefined>(undefined);

  /** A fixed zoom, or a fit to the viewport. As `zoomMode` of `<docx-editor>`. */
  readonly zoomMode: InputSignal<ZoomMode | 'auto' | undefined> = input<
    ZoomMode | 'auto' | undefined
  >(undefined);

  /** How the reader edits saved field results. As `fieldResults` of `<docx-editor>`. */
  readonly fieldResults: InputSignal<FieldResultsMode | undefined> = input<
    FieldResultsMode | undefined
  >(undefined);

  /** Relaxes content-control locks. As `contentLockPolicy` of `<docx-editor>`. */
  readonly contentLockPolicy: InputSignal<ContentLockPolicy | undefined> = input<
    ContentLockPolicy | undefined
  >(undefined);

  /** The caret through a locked inline control. As `lockedControlNavigation` of `<docx-editor>`. */
  readonly lockedControlNavigation: InputSignal<LockedControlNavigation | undefined> = input<
    LockedControlNavigation | undefined
  >(undefined);

  /** Font sources. As `fonts` of `<docx-editor>`. */
  readonly fonts: InputSignal<DocxEditorFonts | undefined> = input<DocxEditorFonts | undefined>(
    undefined
  );

  /** Font shaping limits. As `fontShaping` of `<docx-editor>`. */
  readonly fontShaping: InputSignal<FontShapingOptions | undefined> = input<
    FontShapingOptions | undefined
  >(undefined);

  /** Engine modules, such as the review module. As `modules` of `<docx-editor>`. */
  readonly modules: InputSignal<readonly EditorModule[] | undefined> = input<
    readonly EditorModule[] | undefined
  >(undefined);

  /** The decoder for raster images. As `imageDecodePort` of `<docx-editor>`. */
  readonly imageDecodePort: InputSignal<ImageDecodePort | undefined> = input<
    ImageDecodePort | undefined
  >(undefined);

  /** The viewer's revision markup. As `revisionMarkup` of `<docx-editor>`. */
  readonly revisionMarkup: InputSignal<RevisionMarkupOptions | undefined> = input<
    RevisionMarkupOptions | undefined
  >(undefined);

  /** The first review display. As `reviewDisplayMode` of `<docx-editor>`. */
  readonly reviewDisplayMode: InputSignal<ReviewDisplayMode | undefined> = input<
    ReviewDisplayMode | undefined
  >(undefined);

  /** Mount the review pane when `modules` has a review module. As `reviewPane` of `<docx-editor>`. */
  readonly reviewPane: InputSignalWithTransform<boolean, unknown> = input(true, {
    transform: booleanAttribute,
  });

  /** Emits each change that the design engine commits. As `change` of `<docx-editor>`. */
  readonly change: OutputEmitterRef<DocumentChange> = output<DocumentChange>();

  /** Emits once for each design engine, when its document opened. As `ready` of `<docx-editor>`. */
  readonly ready: OutputEmitterRef<Editor> = output<Editor>();

  /** Emits the snapshot after each selection change. As `selectionChange` of `<docx-editor>`. */
  readonly selectionChange: OutputEmitterRef<EditorSnapshot> = output<EditorSnapshot>();

  /** Emits the errors that the design engine publishes. As `error` of `<docx-editor>`. */
  readonly error: OutputEmitterRef<EditorError> = output<EditorError>();

  /** Emits when the engine refuses to open the template. As `openFailure` of `<docx-editor>`. */
  readonly openFailure: OutputEmitterRef<DocumentOpenFailure> = output<DocumentOpenFailure>();

  /** Emits when a font fails to load. As `fontError` of `<docx-editor>`. */
  readonly fontError: OutputEmitterRef<EditorFontError> = output<EditorFontError>();

  /** Emits the resolved revision markup. As `revisionMarkupChange` of `<docx-editor>`. */
  readonly revisionMarkupChange: OutputEmitterRef<ResolvedRevisionMarkup> =
    output<ResolvedRevisionMarkup>();

  /** Emits after a text block insert. As `textBlockInsert` of `<docx-editor>`. */
  readonly textBlockInsert: OutputEmitterRef<DocxTextBlockInsertEvent> =
    output<DocxTextBlockInsertEvent>();

  /** Emits each text block that the user creates. As `textBlockCreate` of `<docx-editor>`. */
  readonly textBlockCreate: OutputEmitterRef<DocxTextBlock> = output<DocxTextBlock>();

  /** Emits after each brand apply. As `brandApply` of `<docx-editor>`. */
  readonly brandApply: OutputEmitterRef<DocxBrandApplyEvent> = output<DocxBrandApplyEvent>();

  /** Emits the brand id that the user picks. As `brandActiveChange` of `<docx-editor>`. */
  readonly brandActiveChange: OutputEmitterRef<string | null> = output<string | null>();

  /** File > Save in the menu bar runs `save()`, so the schema comes with the bytes. @internal */
  protected readonly menuSave = (): void => {
    void this.save().catch(() => undefined);
  };

  /**
   * The `menu` input with File > Save through `menuSave`, unless the host gives a `saveHandler`.
   * `false` removes the menu bar.
   *
   * @internal
   */
  protected readonly menuOptions: Signal<DocxEditorMenuOptions | false> = computed(() => {
    const menu = this.menu();
    if (menu !== null && typeof menu === 'object') {
      return { ...menu, saveHandler: menu.saveHandler ?? this.menuSave };
    }
    return booleanAttribute(menu ?? true) ? { saveHandler: this.menuSave } : false;
  });

  /** Emits the template bytes, the schema, and the `error` problems after each `save()`. */
  readonly templateChange: OutputEmitterRef<DocxReportTemplateChange> =
    output<DocxReportTemplateChange>();

  private readonly zone = inject(NgZone);
  // By name: in preview, a second `<docx-editor>` shows the filled report.
  private readonly editorRef = viewChild('designEditor', { read: DocxEditorComponent });
  private readonly designButton = viewChild<ElementRef<HTMLButtonElement>>('designButton');
  private readonly previewButton = viewChild<ElementRef<HTMLButtonElement>>('previewButton');
  private readonly injector = inject(Injector);
  private readonly frame = viewChild.required<ElementRef<HTMLElement>>('frame');

  /** The `grid_on` icon of Format > **Grid**. @internal */
  protected readonly gridIcon: readonly string[] = tableChromeIconPaths('grid_on');

  /** The keys that switch the view, for `aria-keyshortcuts`. @internal */
  protected readonly toggleKeys = 'Control+Alt+P';
  /** The keys that switch the view, as the button titles show them. @internal */
  protected readonly toggleLabel = 'Ctrl+Alt+P';

  /** @internal */
  protected readonly chromeDir = injectChromeDir();
  /** @internal */
  protected readonly t: Signal<TFunction>;
  /**
   * The document that the design editor opens: the template, or Word's blank document. A new
   * blank is made only when the template input changes.
   *
   * @internal
   */
  protected readonly document: Signal<DocxReportDesignerTemplate> = computed(
    () => this.template() ?? blankDocumentBytes()
  );

  /**
   * The designer state: the facade, the schema, the catalog, the outline, and the problems.
   *
   * @internal
   */
  readonly state: ReportDesignerState;

  /** The **Design** / **Preview** switch and the fill of the preview. @internal */
  readonly preview: ReportDesignerPreview;

  /** `'preview'` while the filled report shows, else `'design'`. */
  readonly view: Signal<DocxReportDesignerView>;

  /** True when the preview fills with no sample data. @internal */
  protected readonly noSampleData: Signal<boolean> = computed(() => {
    const sample = this.sampleData();
    return sample === null || sample === undefined;
  });

  constructor() {
    const i18n = inject(DocxEditorI18n, { self: true });
    i18n.use(() => this.i18n());
    this.t = i18n.t;
    this.state = new ReportDesignerState({
      editor: () => this.editorRef()?.getEditor() ?? null,
      revision: () => this.editorRef()?.editorContext()?.revision() ?? 0,
      schema: () => this.schema(),
      sampleData: () => this.sampleData(),
      t: () => i18n.t(),
      snap: () => this.snap(),
      showGrid: () => this.showGrid(),
      designView: () => this.view() === 'design',
    });
    this.preview = new ReportDesignerPreview(
      {
        editor: () => this.editorRef()?.getEditor() ?? null,
        sampleData: () => this.sampleData(),
      },
      this.state
    );
    this.view = this.preview.view;
    this.listenToggleKey();
  }

  /**
   * Fill the current template with the sample data and the schema through the configured
   * `DocxReportFiller`, and show the report read-only. The design document, its caret, and its
   * undo history stay. A refused fill shows its rejection code and stays in design view.
   * Resolves when the fill ends, is refused, or is cancelled.
   */
  showPreview(): Promise<void> {
    return this.preview.open();
  }

  /** Show or hide the column grid. The document does not change. @internal */
  protected toggleGrid(): void {
    this.showGrid.update((shown) => !shown);
  }

  /**
   * Return to design view, or cancel a running preview fill. A return from preview puts the focus
   * on the design document.
   */
  showDesign(): void {
    const returning = this.view() === 'preview';
    this.preview.close();
    if (returning) this.focusDesign();
  }

  /**
   * Ctrl+Alt+P (Cmd+Option+P on macOS) switches between design view and preview. In design view
   * it opens the preview; in preview, or while a fill runs, it returns to design view. Focus
   * then goes to the design document, or to the **Preview** button, so the next press works.
   *
   * @internal
   */
  protected onKeydown(event: KeyboardEvent): void {
    if (!isToggleKey(event) || !this.ownsKey(event)) return;
    event.preventDefault();
    event.stopPropagation();
    if (event.repeat) return;
    if (this.view() === 'design' && !this.preview.pending()) {
      void this.showPreview().then(() => {
        if (this.view() === 'preview') this.previewButton()?.nativeElement.focus();
      });
      return;
    }
    this.preview.close();
    this.focusDesign();
  }

  /** After the next render, focus the design document, or the **Design** button without one. */
  private focusDesign(): void {
    afterNextRender(
      () => {
        const editor = this.editorRef()?.getEditor();
        if (editor) editor.focus();
        else this.designButton()?.nativeElement.focus();
      },
      { injector: this.injector }
    );
  }

  /**
   * Listen on the document of the frame, not on the frame. The preview pages are read-only and
   * take no focus, so a click there puts the focus on the body, outside the frame.
   */
  private listenToggleKey(): void {
    const destroyRef = inject(DestroyRef);
    afterNextRender(() => {
      const doc = this.frame().nativeElement.ownerDocument;
      const onKey = (event: KeyboardEvent): void => this.onKeydown(event);
      doc.addEventListener('keydown', onKey, true);
      destroyRef.onDestroy(() => doc.removeEventListener('keydown', onKey, true));
    });
  }

  /** True when the key is for this designer: focus is in its frame, or on no element. */
  private ownsKey(event: KeyboardEvent): boolean {
    const frame = this.frame().nativeElement;
    const doc = frame.ownerDocument;
    const target = event.target;
    if (target === doc || target === doc.body || target === doc.documentElement) return true;
    return target !== null && typeof target === 'object' && 'nodeType' in target
      ? frame.contains(target as Node)
      : false;
  }

  /**
   * Save the template. Returns the DOCX bytes, the schema, and the `error` problems, and emits
   * the same value from `templateChange`. A template with errors is still saved. Rejects when no
   * document is open.
   */
  async save(): Promise<DocxReportTemplateChange> {
    const change = await this.state.save();
    this.zone.run(() => this.templateChange.emit(change));
    return change;
  }
}

/** True for Ctrl+Alt+P, or Cmd+Option+P on macOS. The physical key, so any layout works. */
function isToggleKey(event: KeyboardEvent): boolean {
  return (
    event.code === 'KeyP' && event.altKey && !event.shiftKey && event.ctrlKey !== event.metaKey
  );
}
