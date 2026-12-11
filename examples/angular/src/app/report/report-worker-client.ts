// The page side of `report.worker.ts`: one dedicated worker, one promise for each request.

import type { FillTemplateResult } from '@docx-editor.dev/core/template';
import type {
  FillWorkerRequest,
  PdfWorkerRequest,
  PdfWorkerResponse,
  ReportWorkerRequest,
  ReportWorkerResponse,
  WorkerRequest,
  WorkerResponse,
} from './report-worker-protocol';

/** A request without the fields that the client sets. */
type Job<T> = Omit<T, 'id' | 'kind'>;
type Unsent<T> = T extends unknown ? Omit<T, 'id'> : never;

interface Pending {
  settle(response: WorkerResponse): void;
  /** The worker failed outside a request, or the client stopped it. */
  fail(detail: string): void;
}

function abortError(): DOMException {
  return new DOMException('The report fill was aborted.', 'AbortError');
}

/** Generates reports in one dedicated Web Worker. Call `dispose()` to stop the worker. */
export class ReportWorkerClient {
  private worker: Worker | null = null;
  private nextId = 1;
  private readonly pending = new Map<number, Pending>();

  /**
   * Post the template, the data, and the font bytes to the worker. The promise gives the PDF
   * bytes, or the phase and code of a failure.
   */
  generate(request: Job<ReportWorkerRequest>): Promise<ReportWorkerResponse> {
    return new Promise((resolve) => {
      this.post({ ...request, kind: 'report' }, (id) => ({
        settle: (response) => resolve(response as ReportWorkerResponse),
        fail: (detail) =>
          resolve({
            kind: 'report',
            id,
            ok: false,
            phase: 'fill',
            code: 'worker-error',
            detail,
            scope: { hasDocument: false, hasWindow: false },
          }),
      }));
    });
  }

  /**
   * Fill a template in the worker. The promise gives the result of `fillTemplate`. An abort of
   * `signal` rejects the promise with an `AbortError` at once and stops the fill in the worker.
   */
  fill(request: Job<FillWorkerRequest>, signal?: AbortSignal): Promise<FillTemplateResult> {
    if (signal?.aborted) return Promise.reject(abortError());
    return new Promise((resolve, reject) => {
      // The worker answers in a later task, so `settle` runs after `onAbort` exists.
      const id = this.post({ ...request, kind: 'fill' }, () => ({
        settle: (response) => {
          signal?.removeEventListener('abort', onAbort);
          if (response.kind !== 'fill') return;
          if ('result' in response) resolve(response.result);
          else reject(new Error(response.error));
        },
        fail: (detail) => {
          signal?.removeEventListener('abort', onAbort);
          reject(new Error(detail));
        },
      }));
      const onAbort = () => {
        this.pending.delete(id);
        this.worker?.postMessage({ kind: 'abort', id } satisfies WorkerRequest);
        reject(abortError());
      };
      signal?.addEventListener('abort', onAbort, { once: true });
    });
  }

  /** Export a DOCX as PDF in the worker. */
  exportPdf(request: Job<PdfWorkerRequest>): Promise<PdfWorkerResponse> {
    return new Promise((resolve) => {
      this.post({ ...request, kind: 'pdf' }, (id) => ({
        settle: (response) => resolve(response as PdfWorkerResponse),
        fail: (detail) => resolve({ kind: 'pdf', id, ok: false, code: 'worker-error', detail }),
      }));
    });
  }

  /** Stop the worker. Every open request fails. The next request starts a new worker. */
  dispose(): void {
    this.worker?.terminate();
    this.worker = null;
    this.failAll('The report worker stopped.');
  }

  private post(request: Unsent<WorkerRequest>, pending: (id: number) => Pending): number {
    const worker = this.start();
    const id = this.nextId++;
    this.pending.set(id, pending(id));
    worker.postMessage({ ...request, id } as WorkerRequest);
    return id;
  }

  private failAll(detail: string): void {
    const open = [...this.pending.values()];
    this.pending.clear();
    for (const pending of open) pending.fail(detail);
  }

  private start(): Worker {
    if (this.worker) return this.worker;
    // The Angular builder bundles the worker module from this exact `new Worker(new URL(...))`
    // form, with `tsconfig.worker.json`.
    const worker = new Worker(new URL('./report.worker', import.meta.url), { type: 'module' });
    worker.addEventListener('message', (event: MessageEvent<WorkerResponse>) => {
      const pending = this.pending.get(event.data.id);
      this.pending.delete(event.data.id);
      pending?.settle(event.data);
    });
    // A worker that cannot start or throws outside a request fails every open request.
    worker.addEventListener('error', (event) => {
      this.failAll(event.message || 'The report worker failed.');
    });
    this.worker = worker;
    return worker;
  }
}
