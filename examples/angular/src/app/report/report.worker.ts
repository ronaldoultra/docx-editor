/// <reference lib="webworker" />
// A dedicated Web Worker that generates reports: `fillTemplate` fills the DOCX template with
// the data, and `exportPdf` lays out a DOCX and paints the PDF. Both run here, so the page
// runs no layout work for the report. See `report-worker-protocol.ts` for the three jobs.
//
// The worker has no DOM. `exportPdf` measures text with the PDF font faces, and it fetches the
// packaged substitutes from `/assets`, as the editor does.

import { exportPdf } from '@docx-editor.dev/core/pdf';
import { fillTemplate } from '@docx-editor.dev/core/template';
import type {
  FillWorkerRequest,
  PdfWorkerRequest,
  ReportWorkerRequest,
  ReportWorkerScope,
  WorkerRequest,
  WorkerResponse,
} from './report-worker-protocol';

const scope: ReportWorkerScope = {
  hasDocument: 'document' in globalThis,
  hasWindow: 'window' in globalThis,
};

/** The abort controllers of the running `fill` requests, by request id. */
const running = new Map<number, AbortController>();

function reply(response: WorkerResponse, transfer: Transferable[] = []): void {
  postMessage(response, transfer);
}

async function generate(request: ReportWorkerRequest): Promise<void> {
  const { id } = request;
  const fillStart = performance.now();
  let filled;
  try {
    filled = await fillTemplate(request.template, request.data, { schema: request.schema });
  } catch (error) {
    const failure = { code: errorName(error), detail: errorText(error) };
    reply({ kind: 'report', id, ok: false, phase: 'fill', ...failure, scope });
    return;
  }
  if (!filled.ok) {
    const failure = { code: filled.code, detail: filled.detail };
    reply({ kind: 'report', id, ok: false, phase: 'fill', ...failure, scope });
    return;
  }
  const fill = performance.now() - fillStart;

  const pdfStart = performance.now();
  let pdf;
  try {
    pdf = await exportPdf(filled.bytes, { fonts: request.fonts });
  } catch (error) {
    const failure = { code: errorName(error), detail: errorText(error) };
    reply({ kind: 'report', id, ok: false, phase: 'pdf', ...failure, scope });
    return;
  }
  reply(
    {
      kind: 'report',
      id,
      ok: true,
      docx: filled.bytes,
      pdf: pdf.bytes,
      pageCount: pdf.pageCount,
      fillWarnings: filled.warnings,
      pdfWarnings: pdf.warnings,
      scope,
      times: { fill, pdf: performance.now() - pdfStart },
    },
    [filled.bytes.buffer as ArrayBuffer, pdf.bytes.buffer as ArrayBuffer]
  );
}

async function fill(request: FillWorkerRequest): Promise<void> {
  const { id } = request;
  const controller = new AbortController();
  running.set(id, controller);
  try {
    const result = await fillTemplate(request.template, request.data, {
      ...request.options,
      ...(request.schema === undefined ? {} : { schema: request.schema }),
      signal: controller.signal,
    });
    if (controller.signal.aborted) return;
    reply({ kind: 'fill', id, result }, result.ok ? [result.bytes.buffer as ArrayBuffer] : []);
  } catch (error) {
    // The page already stopped waiting for an aborted fill.
    if (!controller.signal.aborted) reply({ kind: 'fill', id, error: errorText(error) });
  } finally {
    running.delete(id);
  }
}

async function pdf(request: PdfWorkerRequest): Promise<void> {
  const { id } = request;
  try {
    const exported = await exportPdf(request.docx, { fonts: request.fonts });
    reply(
      {
        kind: 'pdf',
        id,
        ok: true,
        pdf: exported.bytes,
        pageCount: exported.pageCount,
        warnings: exported.warnings,
      },
      [exported.bytes.buffer as ArrayBuffer]
    );
  } catch (error) {
    reply({ kind: 'pdf', id, ok: false, code: errorName(error), detail: errorText(error) });
  }
}

function errorName(error: unknown): string {
  return error instanceof Error ? error.name : 'Error';
}

function errorText(error: unknown): string {
  return error instanceof Error ? error.message : String(error);
}

addEventListener('message', (event: MessageEvent<WorkerRequest>) => {
  const request = event.data;
  switch (request.kind) {
    case 'report':
      void generate(request);
      break;
    case 'fill':
      void fill(request);
      break;
    case 'pdf':
      void pdf(request);
      break;
    case 'abort':
      running.get(request.id)?.abort();
      break;
  }
});
