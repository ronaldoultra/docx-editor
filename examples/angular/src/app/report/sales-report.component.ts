// The "Sales by date" report example. The page asks the mock sales API for the flat datasets of
// a company and a period, nests them with `groupRows` and `attachRows`, and gives the template
// and the data to `<docx-editor>`. The fill runs in a dedicated Web Worker through
// `provideDocxReportFiller()`, and the PDF export runs in the same worker.

import {
  ChangeDetectionStrategy,
  Component,
  DestroyRef,
  inject,
  signal,
  viewChild,
} from '@angular/core';
import {
  DocxEditorComponent,
  provideDocxReportFiller,
  type DocxReportFailure,
  type DocxReportFilledEvent,
  type DocxReportFiller,
} from '@docx-editor.dev/angular';
import { packagedFonts } from '@docx-editor.dev/core/fonts';
import { ReportWorkerClient } from './report-worker-client';
import { SAMPLE_COMPANIES, fetchSales, salesQueryProblem, type SalesQuery } from './sales-api';
import { prepareSalesReport } from './sales-report-data';

const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const PDF_MIME = 'application/pdf';
const FILE_NAME = 'vendas-por-data';

/** One worker for the fills and the PDF exports. It starts on the first request. */
const reportWorker = new ReportWorkerClient();

/** Fill each report in the worker. An abort of `signal` stops the fill there too. */
const fillInWorker: DocxReportFiller = ({ template, data, schema, options, signal }) =>
  reportWorker.fill({ template, data, schema, options }, signal);

@Component({
  selector: 'app-sales-report',
  imports: [DocxEditorComponent],
  providers: [provideDocxReportFiller(fillInWorker)],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `
    <form class="options" (submit)="query($event)">
      <label>
        Empresa
        <select data-testid="report-company" (change)="company.set(value($event))">
          @for (name of companies; track name) {
            <option [value]="name" [selected]="company() === name">{{ name }}</option>
          }
        </select>
      </label>
      <label>
        De
        <input
          type="date"
          data-testid="report-start"
          [value]="start()"
          (change)="start.set(value($event))"
        />
      </label>
      <label>
        Até
        <input
          type="date"
          data-testid="report-end"
          [value]="end()"
          (change)="end.set(value($event))"
        />
      </label>
      <button type="submit" data-testid="report-query">Consultar</button>
      <button type="button" data-testid="report-other-data" (click)="loadOtherData()">
        Outros dados
      </button>
      <button
        type="button"
        data-testid="report-download-docx"
        [disabled]="!filled() || busy()"
        (click)="downloadDocx()"
      >
        Baixar DOCX
      </button>
      <button
        type="button"
        data-testid="report-download-pdf"
        [disabled]="!filled() || busy()"
        (click)="downloadPdf()"
      >
        Baixar PDF
      </button>
      <span
        class="status"
        data-testid="report-status"
        [attr.data-fills]="fills()"
        [attr.data-warnings]="warnings()"
        [attr.data-sales]="sales()"
        >{{ status() }}</span
      >
    </form>
    @if (template(); as template) {
      <docx-editor
        [template]="template"
        [reportData]="reportData()"
        [reportSchema]="schema()"
        [fonts]="fonts"
        [title]="fileName"
        (reportFilled)="onFilled($event)"
        (reportFailed)="onFailed($event)"
      />
    }
  `,
})
export class SalesReportComponent {
  protected readonly companies = SAMPLE_COMPANIES;
  protected readonly company = signal(SAMPLE_COMPANIES[0]!);
  protected readonly start = signal('2026-11-01');
  protected readonly end = signal('2026-11-30');
  protected readonly fileName = `${FILE_NAME}.docx`;
  /** Packaged metric-compatible substitutes for Word's default font families. */
  protected readonly fonts = packagedFonts();

  protected readonly template = signal<Uint8Array | null>(null);
  protected readonly schema = signal<unknown>(undefined);
  /** The nested data. A new object makes `<docx-editor>` fill the template again. */
  protected readonly reportData = signal<unknown>(undefined);
  protected readonly status = signal('Carregando o modelo…');
  /** The number of fills that opened, for the browser tests. */
  protected readonly fills = signal(0);
  protected readonly warnings = signal(0);
  protected readonly sales = signal<number | null>(null);
  protected readonly filled = signal(false);
  protected readonly busy = signal(false);

  private readonly editor = viewChild(DocxEditorComponent);
  /** The batch of the mock API. "Outros dados" asks for the next one. */
  private batch = 0;
  /** Only the latest query sets the data. */
  private queryId = 0;

  constructor() {
    inject(DestroyRef).onDestroy(() => reportWorker.dispose());
    void this.loadAssets();
    void this.load();
  }

  protected value(event: Event): string {
    return (event.target as HTMLInputElement | HTMLSelectElement).value;
  }

  protected query(event: Event) {
    event.preventDefault();
    void this.load();
  }

  protected loadOtherData() {
    this.batch += 1;
    void this.load();
  }

  protected onFilled(event: DocxReportFilledEvent) {
    this.fills.update((count) => count + 1);
    this.warnings.set(event.warnings.length);
    this.filled.set(true);
    const warnings = event.warnings.length;
    this.status.set(
      warnings === 0 ? 'Relatório preenchido.' : `Relatório preenchido com ${warnings} aviso(s).`
    );
  }

  protected onFailed(failure: DocxReportFailure) {
    this.filled.set(false);
    this.status.set(`O preenchimento falhou: ${failure.code}.`);
  }

  /** Save the open report, with the edits of the user, as DOCX. */
  protected async downloadDocx() {
    const editor = this.editor();
    if (!editor) return;
    this.busy.set(true);
    try {
      download(new Blob([await editor.save()], { type: DOCX_MIME }), `${FILE_NAME}.docx`);
    } finally {
      this.busy.set(false);
    }
  }

  /** Save the open report, then export it as PDF in the worker. */
  protected async downloadPdf() {
    const editor = this.editor();
    if (!editor) return;
    this.busy.set(true);
    this.status.set('Gerando o PDF…');
    try {
      const docx = new Uint8Array(await editor.save());
      const result = await reportWorker.exportPdf({ docx });
      if (!result.ok) {
        this.status.set(`O PDF falhou: ${result.code}.`);
        return;
      }
      download(new Blob([result.pdf as BlobPart], { type: PDF_MIME }), `${FILE_NAME}.pdf`);
      this.status.set(`PDF gerado: ${result.pageCount} página(s).`);
    } finally {
      this.busy.set(false);
    }
  }

  private async loadAssets() {
    try {
      const [template, schema] = await Promise.all([
        fetchBytes('report/template-sales-by-date.docx'),
        fetchJson('report/sales-by-date.schema.json'),
      ]);
      this.schema.set(schema);
      this.template.set(template);
    } catch (error) {
      this.status.set(`O modelo não carregou: ${message(error)}`);
    }
  }

  /** Ask the API for the sales of the form, then nest them for the template. */
  private async load() {
    const query: SalesQuery = {
      company: this.company(),
      start: this.start(),
      end: this.end(),
      batch: this.batch,
    };
    const problem = salesQueryProblem(query);
    if (problem) {
      this.status.set(problem);
      return;
    }
    const id = ++this.queryId;
    this.status.set('Consultando as vendas…');
    try {
      const response = await fetchSales(query);
      const data = await prepareSalesReport(response);
      if (id !== this.queryId) return;
      this.sales.set(response.vendas.length);
      this.status.set(`Preenchendo o relatório: ${response.vendas.length} venda(s)…`);
      this.reportData.set(data);
    } catch (error) {
      if (id === this.queryId) this.status.set(`A consulta falhou: ${message(error)}`);
    }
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

function message(error: unknown): string {
  return error instanceof Error ? error.message : String(error);
}

function download(blob: Blob, name: string): void {
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = name;
  document.body.append(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}
