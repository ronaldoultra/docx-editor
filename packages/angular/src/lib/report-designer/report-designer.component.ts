// `<docx-report-designer>`: authors a report template and its schema (`report-template-designer`
// design D9). It hosts a `docxEditorRoot` with the packaged toolbar and viewport, turns the design
// view on, and keeps the schema. The design view has the context menu of `<docx-editor>`, so
// a table in a template has the same row, column, and cell actions as in the text editor. The
// panes, the inspector, and the preview build on its state.
//
// The **Design** / **Preview** switch (design D7): in preview, the design content element goes
// away, so the design editor detaches and keeps its caret and undo history, and a second,
// read-only root opens the filled bytes. Only the **Problems** pane stays, with the fill
// warnings. Return to design view destroys the preview root and attaches the design editor.

import {
  ChangeDetectionStrategy,
  Component,
  DestroyRef,
  ElementRef,
  Injector,
  NgZone,
  ViewEncapsulation,
  afterNextRender,
  computed,
  inject,
  input,
  output,
  viewChild,
  type InputSignal,
  type OutputEmitterRef,
  type Signal,
} from '@angular/core';
import type { DocumentSource } from '@docx-editor.dev/core/contracts/editor';
import type { TFunction, Translations } from '@docx-editor.dev/core/i18n';
import type { DocxEditorColorMode } from '../color-mode';
import { DOCX_EDITOR_SCOPED } from '../context';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorContextMenuComponent } from '../context-menu/context-menu.component';
import { DocxEditorI18n, injectChromeDir } from '../i18n';
import { DocxEditorRootDirective, type DocxEditorTranslate } from '../root.directive';
import { DocxEditorMenuComponent } from '../menu/menu-bar.component';
import { DocxEditorToolbarComponent } from '../toolbar/toolbar.component';
import { DocxEditorViewportComponent } from '../viewport.component';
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
    DocxEditorRootDirective,
    DocxEditorMenuComponent,
    DocxEditorToolbarComponent,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    DocxEditorContextMenuComponent,
    DocxReportFieldsPaneComponent,
    DocxReportStructurePaneComponent,
    DocxReportMarkerInspectorComponent,
    DocxReportProblemsPaneComponent,
  ],
  providers: [DocxEditorI18n],
  viewProviders: [{ provide: DOCX_EDITOR_SCOPED, useValue: true }],
  styles: REPORT_DESIGNER_STYLES,
  template: `
    <div
      #frame
      class="docx-editor docx-report-designer-frame"
      data-testid="docx-report-designer"
      [class.dark]="dark()"
      [attr.dir]="chromeDir() ?? null"
    >
      <ng-container
        docxEditorRoot
        #designRoot="docxEditorRoot"
        [document]="document()"
        mode="edit"
        [colorMode]="colorMode()"
        [translate]="translate()"
      >
        <div class="docx-report-designer-chrome">
          <div class="docx-report-designer-modebar" data-testid="docx-report-designer-modebar">
            @if (view() === 'design') {
              <div docxEditorMenu class="docx-report-designer-menu" [saveHandler]="menuSave"></div>
            }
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
          @if (view() === 'design') {
            <fieldset docxEditorToolbar></fieldset>
          }
        </div>
        <div class="docx-report-designer-workspace" data-testid="docx-report-designer-workspace">
          @if (view() === 'design') {
            <aside
              class="docx-report-designer-panes docx-report-designer-panes--start"
              data-testid="docx-report-designer-catalog"
              [attr.aria-label]="t()('report.panes.fields')"
            >
              <docx-report-fields-pane [state]="state" />
            </aside>
            <docx-editor-viewport class="docx-report-designer-viewport">
              <docx-editor-content />
              <!-- The packaged context menu of <docx-editor>: the same table, link, and
                   clipboard rows as the text editor. -->
              <div docxEditorContextMenu></div>
            </docx-editor-viewport>
          } @else {
            <ng-container
              docxEditorRoot
              [document]="preview.bytes()"
              mode="view"
              [colorMode]="colorMode()"
              [translate]="translate()"
            >
              <docx-editor-viewport
                class="docx-report-designer-viewport"
                data-testid="docx-report-designer-preview"
              >
                <docx-editor-content />
              </docx-editor-viewport>
            </ng-container>
          }
          <aside
            class="docx-report-designer-panes docx-report-designer-panes--end"
            data-testid="docx-report-designer-panes"
            [attr.aria-label]="t()('report.toolbar.group')"
          >
            @if (view() === 'design') {
              <docx-report-structure-pane [state]="state" />
              <docx-report-marker-inspector [state]="state" />
            }
            <docx-report-problems-pane [state]="state" [preview]="preview" />
          </aside>
        </div>
      </ng-container>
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

  /** File > Save in the menu bar runs `save()`, so the schema comes with the bytes. @internal */
  protected readonly menuSave = (): void => {
    void this.save().catch(() => undefined);
  };

  /** Emits the template bytes, the schema, and the `error` problems after each `save()`. */
  readonly templateChange: OutputEmitterRef<DocxReportTemplateChange> =
    output<DocxReportTemplateChange>();

  private readonly zone = inject(NgZone);
  private readonly root = viewChild('designRoot', { read: DocxEditorRootDirective });
  private readonly designButton = viewChild<ElementRef<HTMLButtonElement>>('designButton');
  private readonly previewButton = viewChild<ElementRef<HTMLButtonElement>>('previewButton');
  private readonly injector = inject(Injector);
  private readonly frame = viewChild.required<ElementRef<HTMLElement>>('frame');

  /** The keys that switch the view, for `aria-keyshortcuts`. @internal */
  protected readonly toggleKeys = 'Control+Alt+P';
  /** The keys that switch the view, as the button titles show them. @internal */
  protected readonly toggleLabel = 'Ctrl+Alt+P';

  /** @internal */
  protected readonly chromeDir = injectChromeDir();
  /** @internal */
  protected readonly t: Signal<TFunction>;
  /** @internal */
  protected readonly dark: Signal<boolean> = computed(() => this.root()?.context.dark() ?? false);
  /** The document that the root opens: the template, or a blank document. @internal */
  protected readonly document: Signal<DocumentSource> = computed(() => this.template() ?? 'blank');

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
      editor: () => this.root()?.context.editor() ?? null,
      revision: () => this.root()?.context.revision() ?? 0,
      schema: () => this.schema(),
      sampleData: () => this.sampleData(),
      t: () => i18n.t(),
    });
    this.preview = new ReportDesignerPreview(
      {
        editor: () => this.root()?.context.editor() ?? null,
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

  /** Return to design view, or cancel a running preview fill. */
  showDesign(): void {
    this.preview.close();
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
    this.showDesign();
    afterNextRender(
      () => {
        const editor = this.root()?.context.editor();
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
