import {
  DestroyRef,
  NgZone,
  computed,
  effect,
  inject,
  signal,
  untracked,
  type Signal,
} from '@angular/core';
import type { FillTemplateResult, TemplateFillWarning } from '@docx-editor.dev/core/template';
import type { DocxEditorDocument } from '../docx-editor.component';
import {
  DOCX_REPORT_FILLER,
  defaultDocxReportFiller,
  type DocxReportFiller,
  type DocxReportOptions,
} from './report-filler';
import { DocxReportOpenFailureSource } from './report-open-failure';

/**
 * A fill that `<docx-editor>` refused: the typed rejection of `fillTemplate`. A filler that
 * throws gives the code `fill-failed`.
 *
 * @public
 */
export type DocxReportFailure = Extract<FillTemplateResult, { readonly ok: false }>;

/**
 * The value of the `reportFilled` output of `<docx-editor>`.
 *
 * @public
 */
export interface DocxReportFilledEvent {
  /** The filled DOCX bytes that the component opened. Do not change them. */
  readonly bytes: Uint8Array;
  /** The fill warnings, such as `missing-value`. */
  readonly warnings: readonly TemplateFillWarning[];
}

/** The report inputs and outputs of `<docx-editor>`. The outputs emit inside the zone. */
export interface ReportFillHost {
  readonly template: Signal<DocxEditorDocument | null | undefined>;
  readonly reportData: Signal<unknown>;
  readonly reportSchema: Signal<unknown>;
  readonly reportOptions: Signal<DocxReportOptions | undefined>;
  readonly reportFilled: { emit(event: DocxReportFilledEvent): void };
  readonly reportFailed: { emit(failure: DocxReportFailure): void };
}

/** The state of the report fill of one `<docx-editor>`. */
export interface ReportFillState {
  /** True while `template` is set. Then `document` replaces the `document` input. */
  readonly active: Signal<boolean>;
  /** The filled bytes of the latest fill, or `undefined` before one ends. */
  readonly document: Signal<Uint8Array | undefined>;
  /** True while the component waits for data or for the running fill. */
  readonly pending: Signal<boolean>;
  /** The refused latest fill, or `null`. */
  readonly failure: Signal<DocxReportFailure | null>;
}

function bytesOf(source: DocxEditorDocument): Uint8Array {
  return ArrayBuffer.isView(source) ? source : new Uint8Array(source);
}

function isAbort(error: unknown): boolean {
  return typeof error === 'object' && error !== null && (error as Error).name === 'AbortError';
}

function thrownFailure(error: unknown): DocxReportFailure {
  const detail = error instanceof Error ? error.message : String(error);
  return Object.freeze({ ok: false as const, code: 'fill-failed' as const, detail });
}

/**
 * Fill the `template` input of `<docx-editor>` with its report data, outside the Angular zone.
 * A new reference of any input aborts the running fill and starts a new one. Only the latest
 * fill opens or fails. Call it in a field initializer after the report inputs and outputs: it
 * reads them only in its effect.
 */
export function injectReportFill(host: ReportFillHost): ReportFillState {
  const zone = inject(NgZone);
  const filler: DocxReportFiller =
    inject(DOCX_REPORT_FILLER, { optional: true }) ?? defaultDocxReportFiller;
  const document = signal<Uint8Array | undefined>(undefined);
  const pending = signal(false);
  const failure = signal<DocxReportFailure | null>(null);
  const active = computed(() => {
    const template = host.template();
    return template !== null && template !== undefined;
  });
  let running: AbortController | null = null;
  const abortRunning = (): void => {
    running?.abort();
    running = null;
  };

  effect(() => {
    const template = host.template();
    const data = host.reportData();
    const schema = host.reportSchema();
    const options = host.reportOptions();
    untracked(() => {
      abortRunning();
      if (template === null || template === undefined) {
        document.set(undefined);
        failure.set(null);
        pending.set(false);
        return;
      }
      // A failure stays on screen until the next fill starts.
      pending.set(true);
      if (data === null || data === undefined) return;
      failure.set(null);
      const controller = new AbortController();
      running = controller;
      const request = {
        template: bytesOf(template),
        data,
        schema,
        options,
        signal: controller.signal,
      };
      const settle = (result: FillTemplateResult): void => {
        if (controller.signal.aborted) return;
        running = null;
        zone.run(() => {
          pending.set(false);
          if (result.ok) {
            document.set(result.bytes);
            host.reportFilled.emit({ bytes: result.bytes, warnings: result.warnings });
          } else {
            failure.set(result);
            host.reportFailed.emit(result);
          }
        });
      };
      zone.runOutsideAngular(() => {
        let fill: Promise<FillTemplateResult>;
        try {
          fill = filler(request);
        } catch (error) {
          fill = Promise.reject(error);
        }
        fill.then(settle, (error: unknown) => {
          if (controller.signal.aborted || isAbort(error)) return;
          settle(thrownFailure(error));
        });
      });
    });
  });
  inject(DestroyRef).onDestroy(abortRunning);
  inject(DocxReportOpenFailureSource, { self: true, optional: true })?.use(failure);

  return {
    active,
    document: document.asReadonly(),
    pending: pending.asReadonly(),
    failure: failure.asReadonly(),
  };
}
