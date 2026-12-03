// `<docx-report-designer>`: authors a report template and its schema (`report-template-designer`
// design D9). It hosts a `docxEditorRoot` with the packaged toolbar and viewport, turns the design
// view on, and keeps the schema. The panes, the inspector, and the preview build on its state.

import {
  ChangeDetectionStrategy,
  Component,
  NgZone,
  ViewEncapsulation,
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
import { DOCX_EDITOR_SCOPED } from '../context';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorI18n, injectChromeDir } from '../i18n';
import { DocxEditorRootDirective, type DocxEditorTranslate } from '../root.directive';
import { DocxEditorToolbarComponent } from '../toolbar/toolbar.component';
import { DocxEditorViewportComponent } from '../viewport.component';
import { DocxReportFieldsPaneComponent } from './fields-pane.component';
import { DocxReportMarkerInspectorComponent } from './marker-inspector.component';
import { DocxReportProblemsPaneComponent } from './problems-pane.component';
import { DocxReportStructurePaneComponent } from './structure-pane.component';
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
    DocxEditorToolbarComponent,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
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
      class="docx-editor docx-report-designer-frame"
      data-testid="docx-report-designer"
      [class.dark]="dark()"
      [attr.dir]="chromeDir() ?? null"
    >
      <ng-container docxEditorRoot [document]="document()" mode="edit" [translate]="translate()">
        <div class="docx-report-designer-chrome">
          <fieldset docxEditorToolbar></fieldset>
        </div>
        <div class="docx-report-designer-workspace" data-testid="docx-report-designer-workspace">
          <docx-editor-viewport class="docx-report-designer-viewport">
            <docx-editor-content />
          </docx-editor-viewport>
          <aside
            class="docx-report-designer-panes"
            data-testid="docx-report-designer-panes"
            [attr.aria-label]="t()('report.toolbar.group')"
          >
            <docx-report-fields-pane [state]="state" />
            <docx-report-structure-pane [state]="state" />
            <docx-report-marker-inspector [state]="state" />
            <docx-report-problems-pane [state]="state" />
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

  /** Translations over the default catalogs. */
  readonly i18n: InputSignal<Translations | undefined> = input<Translations | undefined>(undefined);

  /** The engine's label function, as `docxEditorRoot` takes it. */
  readonly translate: InputSignal<DocxEditorTranslate | undefined> = input<
    DocxEditorTranslate | undefined
  >(undefined);

  /** Emits the template bytes, the schema, and the `error` problems after each `save()`. */
  readonly templateChange: OutputEmitterRef<DocxReportTemplateChange> =
    output<DocxReportTemplateChange>();

  private readonly zone = inject(NgZone);
  private readonly root = viewChild(DocxEditorRootDirective);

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
