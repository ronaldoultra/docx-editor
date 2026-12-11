// The messages between the page and `report.worker.ts`. Every value is a structured-clone
// value, so the template, the data, and the font bytes go to the worker as they are, and the
// result bytes come back without a copy.
//
// The worker does three jobs: `report` fills a template and exports the result as PDF in one
// request, `fill` only fills a template (the `<docx-editor>` filler), and `pdf` only exports a
// DOCX as PDF. An `abort` message stops a running `fill`.

import type { PdfExportWarning, PdfFontFace } from '@docx-editor.dev/core/pdf';
import type {
  FillTemplateOptions,
  FillTemplateResult,
  TemplateFillWarning,
} from '@docx-editor.dev/core/template';

/** One report to generate: fill the template with the data, then export the result as PDF. */
export interface ReportWorkerRequest {
  readonly kind: 'report';
  readonly id: number;
  /** The DOCX template. */
  readonly template: Uint8Array;
  /** The prepared data, for example the output of `groupRows` and `attachRows`. */
  readonly data: unknown;
  /** The template schema, as parsed JSON. */
  readonly schema?: unknown;
  /** Font faces for the PDF. The packaged substitutes cover the families they do not name. */
  readonly fonts?: readonly PdfFontFace[];
}

/** One fill of a template, with the options of `fillTemplate` except `schema` and `signal`. */
export interface FillWorkerRequest {
  readonly kind: 'fill';
  readonly id: number;
  readonly template: Uint8Array;
  readonly data: unknown;
  readonly schema?: unknown;
  readonly options?: Omit<FillTemplateOptions, 'schema' | 'signal'>;
}

/** One PDF export of a DOCX, for example the saved bytes of an edited report. */
export interface PdfWorkerRequest {
  readonly kind: 'pdf';
  readonly id: number;
  readonly docx: Uint8Array;
  readonly fonts?: readonly PdfFontFace[];
}

/** Stop the `fill` request with this id. The worker then sends no response for it. */
export interface AbortWorkerRequest {
  readonly kind: 'abort';
  readonly id: number;
}

export type WorkerRequest =
  ReportWorkerRequest | FillWorkerRequest | PdfWorkerRequest | AbortWorkerRequest;

/** What the worker found about its own global scope. */
export interface ReportWorkerScope {
  /** True when the worker has a `document` global. A dedicated worker has none. */
  readonly hasDocument: boolean;
  /** True when the worker has a `window` global. */
  readonly hasWindow: boolean;
}

/** The time of each phase in the worker, in milliseconds. */
export interface ReportWorkerTimes {
  readonly fill: number;
  readonly pdf: number;
}

export type ReportWorkerResponse =
  | {
      readonly kind: 'report';
      readonly id: number;
      readonly ok: true;
      /** The filled DOCX. */
      readonly docx: Uint8Array;
      readonly pdf: Uint8Array;
      readonly pageCount: number;
      readonly fillWarnings: readonly TemplateFillWarning[];
      readonly pdfWarnings: readonly PdfExportWarning[];
      readonly scope: ReportWorkerScope;
      readonly times: ReportWorkerTimes;
    }
  | {
      readonly kind: 'report';
      readonly id: number;
      readonly ok: false;
      /** The phase that failed. */
      readonly phase: 'fill' | 'pdf';
      /** The rejection code of `fillTemplate`, or the error name of a thrown error. */
      readonly code: string;
      readonly detail?: string;
      readonly scope: ReportWorkerScope;
    };

/** The result of a `fill` request, or the text of an error that `fillTemplate` threw. */
export type FillWorkerResponse =
  | { readonly kind: 'fill'; readonly id: number; readonly result: FillTemplateResult }
  | { readonly kind: 'fill'; readonly id: number; readonly error: string };

export type PdfWorkerResponse =
  | {
      readonly kind: 'pdf';
      readonly id: number;
      readonly ok: true;
      readonly pdf: Uint8Array;
      readonly pageCount: number;
      readonly warnings: readonly PdfExportWarning[];
    }
  | {
      readonly kind: 'pdf';
      readonly id: number;
      readonly ok: false;
      readonly code: string;
      readonly detail: string;
    };

export type WorkerResponse = ReportWorkerResponse | FillWorkerResponse | PdfWorkerResponse;
