import { InjectionToken, type Provider } from '@angular/core';
import type { FillTemplateOptions, FillTemplateResult } from '@docx-editor.dev/core/template';

/**
 * The fill options that `<docx-editor>` takes in its `reportOptions` input: the options of
 * `fillTemplate` without `schema` and `signal`, which the component sets itself.
 *
 * @public
 */
export type DocxReportOptions = Omit<FillTemplateOptions, 'schema' | 'signal'>;

/**
 * One fill that `<docx-editor>` asks a {@link DocxReportFiller} for.
 *
 * @public
 */
export interface DocxReportFillRequest {
  /** The template DOCX bytes. Do not change them: the component keeps the reference. */
  readonly template: Uint8Array;
  /** The data object of the report. */
  readonly data: unknown;
  /** The template schema, as parsed JSON, or `undefined`. */
  readonly schema: unknown;
  /** The fill options, or `undefined`. */
  readonly options: DocxReportOptions | undefined;
  /** Aborted when a newer fill starts or the component goes away. */
  readonly signal: AbortSignal;
}

/**
 * Fills a report template. It returns the result of `fillTemplate`: the filled bytes and the
 * warnings, or a typed rejection. When `signal` aborts, it may reject or resolve; the component
 * ignores the outcome of an aborted fill.
 *
 * @public
 */
export type DocxReportFiller = (request: DocxReportFillRequest) => Promise<FillTemplateResult>;

/**
 * The default filler. It imports `@docx-editor.dev/core/template` on its first call, so a host
 * that never sets `template` does not load the template engine, and calls `fillTemplate` on the
 * calling thread.
 *
 * @public
 */
export const defaultDocxReportFiller: DocxReportFiller = async (request) => {
  const { fillTemplate } = await import('@docx-editor.dev/core/template');
  return fillTemplate(request.template, request.data, {
    ...request.options,
    ...(request.schema === undefined ? {} : { schema: request.schema }),
    signal: request.signal,
  });
};

/**
 * The report filler of the `<docx-editor>` elements below the provider. Without a provider,
 * the component uses {@link defaultDocxReportFiller}.
 *
 * @public
 */
export const DOCX_REPORT_FILLER = new InjectionToken<DocxReportFiller>('DOCX_REPORT_FILLER');

/**
 * Replace the report filler of the `<docx-editor>` elements below, for example with a function
 * that posts the template and the data to a Web Worker.
 *
 * @example
 * ```ts
 * providers: [
 *   provideDocxReportFiller(({ template, data, schema, options, signal }) =>
 *     fillInWorker({ template, data, schema, options }, signal)
 *   ),
 * ]
 * ```
 *
 * @public
 */
export function provideDocxReportFiller(filler: DocxReportFiller): Provider {
  return { provide: DOCX_REPORT_FILLER, useValue: filler };
}
