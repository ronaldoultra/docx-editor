// A button that generates the "Sales by date" report as PDF in a dedicated Web Worker. It
// proves the worker path of `fillTemplate` and `exportPdf`: the page only prepares the data
// and posts it, and the worker returns the PDF bytes.

import { ChangeDetectionStrategy, Component, OnDestroy, signal } from '@angular/core';
import type { ReportWorkerResponse } from './report-worker-protocol';
import { ReportWorkerClient } from './report-worker-client';
import { prepareSalesReport, type FlatSales } from './sales-report-data';

const PDF_MIME = 'application/pdf';

/** What the last run gave, for the status line and the browser tests. */
interface ProbeResult {
  readonly response: ReportWorkerResponse;
  /** The longest gap between two animation frames of the page while the worker ran. */
  readonly longestFrameGap: number;
  /** The first five bytes of the PDF, as text. */
  readonly header: string;
  readonly url: string | null;
}

@Component({
  selector: 'app-report-worker-probe',
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `
    <button type="button" data-testid="report-worker-run" [disabled]="running()" (click)="run()">
      PDF do relatório (worker)
    </button>
    @if (result(); as last) {
      <span
        class="status"
        data-testid="report-worker-result"
        [attr.data-ok]="last.response.ok"
        [attr.data-pages]="last.response.ok ? last.response.pageCount : null"
        [attr.data-bytes]="last.response.ok ? last.response.pdf.byteLength : null"
        [attr.data-header]="last.header"
        [attr.data-has-document]="last.response.scope.hasDocument"
        [attr.data-has-window]="last.response.scope.hasWindow"
        [attr.data-pdf-warnings]="pdfWarnings(last.response)"
        [attr.data-frame-gap]="last.longestFrameGap"
      >
        @if (last.response.ok) {
          PDF: {{ last.response.pageCount }} página(s), {{ last.response.pdf.byteLength }} bytes
          @if (last.url) {
            · <a [href]="last.url" download="vendas-por-data.pdf">Baixar</a>
          }
        } @else {
          Falha em {{ last.response.phase }}: {{ last.response.code }}
        }
      </span>
    } @else if (running()) {
      <span class="status" data-testid="report-worker-running">Gerando…</span>
    }
  `,
})
export class ReportWorkerProbeComponent implements OnDestroy {
  protected readonly running = signal(false);
  protected readonly result = signal<ProbeResult | null>(null);
  private readonly client = new ReportWorkerClient();

  protected async run() {
    this.running.set(true);
    this.release();
    this.result.set(null);
    try {
      const [template, data, schema] = await Promise.all([
        fetchBytes('report/template-sales-by-date.docx'),
        prepareData(),
        fetchJson('report/sales-by-date.schema.json'),
      ]);
      const frames = watchFrames();
      const response = await this.client.generate({ template, data, schema });
      const longestFrameGap = frames.stop();
      const header = response.ok ? String.fromCharCode(...response.pdf.subarray(0, 5)) : '';
      const url = response.ok
        ? URL.createObjectURL(new Blob([response.pdf as BlobPart], { type: PDF_MIME }))
        : null;
      this.result.set({ response, longestFrameGap, header, url });
    } finally {
      this.running.set(false);
    }
  }

  protected pdfWarnings(response: ReportWorkerResponse): string {
    return response.ok ? response.pdfWarnings.map((warning) => warning.code).join(' ') : '';
  }

  ngOnDestroy() {
    this.release();
    this.client.dispose();
  }

  private release() {
    const url = this.result()?.url;
    if (url) URL.revokeObjectURL(url);
  }
}

async function fetchBytes(path: string): Promise<Uint8Array> {
  const response = await fetch(path);
  if (!response.ok) throw new Error(`${path}: HTTP ${response.status}`);
  return new Uint8Array(await response.arrayBuffer());
}

async function fetchJson(path: string): Promise<unknown> {
  const response = await fetch(path);
  if (!response.ok) throw new Error(`${path}: HTTP ${response.status}`);
  return response.json();
}

/** The sample datasets, nested for the template. */
async function prepareData(): Promise<unknown> {
  return prepareSalesReport((await fetchJson('report/sales-by-date.json')) as FlatSales);
}

/** Measure the longest gap between animation frames until `stop()`. */
function watchFrames(): { stop(): number } {
  let last = performance.now();
  let longest = 0;
  let handle = requestAnimationFrame(function tick(now) {
    longest = Math.max(longest, now - last);
    last = now;
    handle = requestAnimationFrame(tick);
  });
  return {
    stop() {
      cancelAnimationFrame(handle);
      return Math.round(Math.max(longest, performance.now() - last));
    },
  };
}
