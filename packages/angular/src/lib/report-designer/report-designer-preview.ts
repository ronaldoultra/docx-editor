// The **Design** / **Preview** switch of `<docx-report-designer>` (`report-template-designer`
// design D7, `angular-report-designer`: "Design and preview switch").
//
// Preview saves the current revision of the design editor, fills it with the sample data and the
// schema through the configured `DocxReportFiller`, and opens the filled bytes in a second
// `<docx-editor mode="view">` (`report-designer-editor-parity` design D4). The design editor stays
// attached with `hidden` and `inert`, so it keeps its document, selection, and undo history.
// Return to design view destroys the preview editor and shows the design editor again.
//
// The fill warnings stay until the next preview opens. Each warning links to the marker whose
// path it names: activating it returns to design view and selects that marker.

import {
  DestroyRef,
  Injector,
  NgZone,
  afterNextRender,
  inject,
  signal,
  type Signal,
} from '@angular/core';
import type { DocxEditorInstance, TemplateOutlineEntry } from '@docx-editor.dev/core/editor';
import type { FillTemplateResult, TemplateFillWarning } from '@docx-editor.dev/core/template';
import type { DocxReportFailure } from '../report/report-fill';
import {
  DOCX_REPORT_FILLER,
  defaultDocxReportFiller,
  type DocxReportFiller,
} from '../report/report-filler';
import type { ReportDesignerState } from './report-designer-state';

/**
 * The view of `<docx-report-designer>`: `'design'` to edit the template, or `'preview'` to read
 * the report filled with the sample data.
 *
 * @public
 */
export type DocxReportDesignerView = 'design' | 'preview';

/** What the preview reads from the component. */
export interface ReportPreviewSources {
  /** The engine of the design root, or null before it exists. */
  readonly editor: () => DocxEditorInstance | null;
  /** The `sampleData` input. */
  readonly sampleData: () => unknown;
}

function isAbort(error: unknown): boolean {
  return typeof error === 'object' && error !== null && (error as Error).name === 'AbortError';
}

function thrownFailure(error: unknown): DocxReportFailure {
  const detail = error instanceof Error ? error.message : String(error);
  return Object.freeze({ ok: false as const, code: 'fill-failed' as const, detail });
}

/**
 * The marker of the design outline that a fill warning names: the same written path in the same
 * part. Null when the marker is gone.
 */
export function markerOfWarning(
  markers: readonly TemplateOutlineEntry[],
  warning: TemplateFillWarning
): TemplateOutlineEntry | null {
  return (
    markers.find(
      (marker) =>
        marker.kind !== 'invalid' &&
        marker.path === warning.path &&
        marker.partName === warning.partName
    ) ?? null
  );
}

/**
 * The preview of one report designer. Create it in an injection context: it reads the filler,
 * and it aborts the running fill when the component goes away.
 */
export class ReportDesignerPreview {
  private readonly zone = inject(NgZone);
  private readonly injector = inject(Injector);
  private readonly filler: DocxReportFiller =
    inject(DOCX_REPORT_FILLER, { optional: true }) ?? defaultDocxReportFiller;
  private readonly viewSignal = signal<DocxReportDesignerView>('design');
  private readonly bytesSignal = signal<Uint8Array | null>(null);
  private readonly pendingSignal = signal(false);
  private readonly failureSignal = signal<DocxReportFailure | null>(null);
  private readonly warningsSignal = signal<readonly TemplateFillWarning[]>([]);
  private running: AbortController | null = null;

  /** `'preview'` while the filled report shows, else `'design'`. */
  readonly view: Signal<DocxReportDesignerView> = this.viewSignal.asReadonly();

  /** The filled bytes that the preview editor opens, or null in design view. */
  readonly bytes: Signal<Uint8Array | null> = this.bytesSignal.asReadonly();

  /** True while a fill runs. The design view stays until it ends. */
  readonly pending: Signal<boolean> = this.pendingSignal.asReadonly();

  /** The refused latest fill, or null. A refused fill stays in design view. */
  readonly failure: Signal<DocxReportFailure | null> = this.failureSignal.asReadonly();

  /** The warnings of the latest preview fill. */
  readonly warnings: Signal<readonly TemplateFillWarning[]> = this.warningsSignal.asReadonly();

  constructor(
    private readonly sources: ReportPreviewSources,
    private readonly state: ReportDesignerState
  ) {
    inject(DestroyRef).onDestroy(() => this.abortRunning());
  }

  /**
   * Fill the current revision and show it read-only. With no sample data, the fill uses an
   * empty object, so each field shows empty with a `missing-value` warning. Resolves when the
   * fill ends, is refused, or is cancelled.
   */
  async open(): Promise<void> {
    const editor = this.sources.editor();
    if (!editor || this.pendingSignal() || this.viewSignal() === 'preview') return;
    const controller = new AbortController();
    this.running = controller;
    this.pendingSignal.set(true);
    this.failureSignal.set(null);
    this.warningsSignal.set([]);
    const data = this.sources.sampleData() ?? {};
    const schema = this.state.fillSchema();
    const result = await this.zone.runOutsideAngular(
      async (): Promise<FillTemplateResult | null> => {
        try {
          const template = new Uint8Array(await editor.save());
          if (controller.signal.aborted) return null;
          return await this.filler({
            template,
            data,
            schema,
            options: undefined,
            signal: controller.signal,
          });
        } catch (error) {
          return controller.signal.aborted || isAbort(error) ? null : thrownFailure(error);
        }
      }
    );
    // A cancelled or replaced fill changes nothing.
    if (controller.signal.aborted || this.running !== controller) return;
    this.running = null;
    this.zone.run(() => {
      this.pendingSignal.set(false);
      if (!result) return;
      if (!result.ok) {
        this.failureSignal.set(result);
        return;
      }
      this.warningsSignal.set(result.warnings);
      this.bytesSignal.set(result.bytes);
      this.viewSignal.set('preview');
    });
  }

  /** Cancel the running fill through its `AbortSignal`. The design view stays. */
  cancel(): void {
    if (!this.running) return;
    this.abortRunning();
    this.pendingSignal.set(false);
  }

  /** Return to design view. The design editor shows again with its caret and undo history. */
  close(): void {
    this.cancel();
    this.viewSignal.set('design');
    this.bytesSignal.set(null);
  }

  /** Clear the message of a refused fill. */
  dismissFailure(): void {
    this.failureSignal.set(null);
  }

  /** The marker that a warning names, in the current design outline, or null. */
  markerOf(warning: TemplateFillWarning): TemplateOutlineEntry | null {
    return markerOfWarning(this.state.markers(), warning);
  }

  /**
   * Return to design view and select the marker that a warning names. False when the marker is
   * no longer in the document.
   */
  selectWarning(warning: TemplateFillWarning): boolean {
    const marker = this.markerOf(warning);
    if (!marker) return false;
    if (this.viewSignal() === 'design') return this.state.selectMarker(marker);
    this.close();
    // The design editor shows again in the next render, so the selection scrolls into view there.
    afterNextRender(() => this.state.selectMarker(marker), { injector: this.injector });
    return true;
  }

  private abortRunning(): void {
    this.running?.abort();
    this.running = null;
  }
}
