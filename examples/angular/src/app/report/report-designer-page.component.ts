// The "Report designer" example. The page opens a sample template in `<docx-report-designer>`
// with its schema and its sample data. "Sales by date" nests its flat sample data with
// `groupRows` and `attachRows`; the other samples ship their data already nested. The preview
// fills the template in the report Web Worker through `provideDocxReportFiller()`. The page
// downloads the template and the schema that `save()` returns, and a PDF of the template filled
// with the sample data, as the preview shows it.

import {
  ChangeDetectionStrategy,
  Component,
  DestroyRef,
  inject,
  model,
  signal,
  viewChild,
} from '@angular/core';
import {
  DocxReportDesignerComponent,
  provideDocxReportFiller,
  type DocxEditorColorMode,
  type DocxReportFiller,
  type DocxReportTemplateChange,
} from '@docx-editor.dev/angular';
import { blankDocumentBytes } from '@docx-editor.dev/core/editor';
import { ReportWorkerClient } from './report-worker-client';
import { prepareSalesReport, type FlatSales } from './sales-report-data';

const DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
const JSON_MIME = 'application/json';
const PDF_MIME = 'application/pdf';

/** A sample template, its schema, and its sample data, in `public/report/`. */
interface DesignerSample {
  readonly id: string;
  readonly label: string;
  /** The file name of the template, without `.docx`. Downloads use it too. */
  readonly template: string;
  readonly schema: string;
  readonly data: string;
  /** True when the data file holds the flat sales of "Sales by date", to nest first. */
  readonly flat?: boolean;
}

const SAMPLES: readonly DesignerSample[] = [
  {
    id: 'sales-by-date',
    label: 'Vendas por data',
    template: 'template-sales-by-date',
    schema: 'sales-by-date.schema.json',
    data: 'sales-by-date.json',
    flat: true,
  },
  {
    id: 'sales-report',
    label: 'Relatório de vendas (completo)',
    template: 'template-sales-report',
    schema: 'sales-report.schema.json',
    data: 'sales-report.json',
  },
  {
    id: 'sales-simplified',
    label: 'Vendas por data (simplificado)',
    template: 'template-sales-simplified',
    schema: 'sales-simplified.schema.json',
    data: 'sales-simplified.json',
  },
];

/** One worker for the preview fills of the designer. It starts on the first preview. */
const designerWorker = new ReportWorkerClient();

/** Fill each preview in the worker. An abort of `signal` stops the fill there too. */
const fillInWorker: DocxReportFiller = ({ template, data, schema, options, signal }) =>
  designerWorker.fill({ template, data, schema, options }, signal);

@Component({
  selector: 'app-report-designer-page',
  imports: [DocxReportDesignerComponent],
  providers: [provideDocxReportFiller(fillInWorker)],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `
    <div class="options">
      <button type="button" data-testid="designer-new" (click)="newTemplate()">Novo modelo</button>
      <label>
        Modelo
        <select
          data-testid="designer-model"
          [disabled]="loading()"
          (change)="pickSample(value($event))"
        >
          @for (sample of samples; track sample.id) {
            <option [value]="sample.id" [selected]="sampleId() === sample.id">
              {{ sample.label }}
            </option>
          }
        </select>
      </label>
      <button
        type="button"
        data-testid="designer-sample"
        [disabled]="loading()"
        (click)="openSample()"
      >
        Modelo de exemplo
      </button>
      <button
        type="button"
        data-testid="designer-download-template"
        [disabled]="!ready() || busy()"
        (click)="download('template')"
      >
        Baixar modelo
      </button>
      <button
        type="button"
        data-testid="designer-download-schema"
        [disabled]="!ready() || busy()"
        (click)="download('schema')"
      >
        Baixar esquema
      </button>
      <button
        type="button"
        data-testid="designer-download-pdf"
        [disabled]="!ready() || busy()"
        (click)="downloadPdf()"
      >
        Baixar PDF
      </button>
      <label>
        Tema
        <select data-testid="designer-theme" (change)="colorMode.set(pickColorMode($event))">
          <option value="dark" [selected]="colorMode() === 'dark'">Escuro</option>
          <option value="light" [selected]="colorMode() === 'light'">Claro</option>
          <option value="system" [selected]="colorMode() === 'system'">Sistema</option>
        </select>
      </label>
      <span class="status" data-testid="designer-status" [attr.data-errors]="errors()">{{
        status()
      }}</span>
    </div>
    @if (ready()) {
      <docx-report-designer
        [template]="template()"
        [schema]="schema()"
        [sampleData]="sampleData()"
        [colorMode]="colorMode()"
        (templateChange)="onSaved($event)"
      />
    }
  `,
})
export class ReportDesignerPageComponent {
  /** The chrome theme. The app shares it with the packaged editor. */
  readonly colorMode = model<DocxEditorColorMode>('dark');
  /** The template bytes. A new reference opens a new template. */
  protected readonly template = signal<Uint8Array | null>(null);
  protected readonly schema = signal<unknown>(undefined);
  /** The sample data, nested for the template. */
  protected readonly sampleData = signal<unknown>(undefined);
  protected readonly ready = signal(false);
  protected readonly busy = signal(false);
  protected readonly samples = SAMPLES;
  /** The sample that "Modelo de exemplo" opens. */
  protected readonly sampleId = signal(SAMPLES[0]!.id);
  /** True while a sample loads. */
  protected readonly loading = signal(false);
  protected readonly status = signal('Carregando o modelo…');
  /** The number of `error` problems of the last save, for the browser tests. */
  protected readonly errors = signal<number | null>(null);

  private readonly designer = viewChild(DocxReportDesignerComponent);
  /** The loaded samples, by id, kept to open them again. */
  private readonly loaded = new Map<string, LoadedSample>();

  constructor() {
    inject(DestroyRef).onDestroy(() => designerWorker.dispose());
    void this.pickSample(SAMPLES[0]!.id);
  }

  /** Load a sample once, then open it with its data. */
  protected async pickSample(id: string) {
    const sample = SAMPLES.find((entry) => entry.id === id);
    if (!sample) return;
    this.sampleId.set(id);
    this.loading.set(true);
    this.status.set('Carregando o modelo…');
    try {
      let loaded = this.loaded.get(id);
      if (!loaded) {
        loaded = await loadSample(sample);
        this.loaded.set(id, loaded);
      }
      // The user may pick another sample while this one loads.
      if (this.sampleId() !== id) return;
      this.sampleData.set(loaded.data);
      this.openSample();
      this.ready.set(true);
    } catch (error) {
      this.status.set(`O modelo não carregou: ${message(error)}`);
    } finally {
      if (this.sampleId() === id) this.loading.set(false);
    }
  }

  /** Open a blank template. The sample data stays, so the fields come from it. */
  protected newTemplate() {
    const created = blankDocumentBytes();
    const copy = new Uint8Array(created.byteLength);
    copy.set(created);
    this.schema.set(undefined);
    this.template.set(copy);
    this.errors.set(null);
    this.status.set('Novo modelo.');
  }

  /** Open the picked sample template and its schema again. */
  protected openSample() {
    const sample = this.loaded.get(this.sampleId());
    if (!sample) return;
    this.sampleData.set(sample.data);
    this.schema.set(sample.schema);
    // A new reference, so the designer opens the template again.
    this.template.set(sample.template.slice());
    this.errors.set(null);
    this.status.set('Modelo de exemplo.');
  }

  /** Save the template, then download the DOCX or the schema JSON. */
  protected async download(file: 'template' | 'schema') {
    const designer = this.designer();
    if (!designer) return;
    const fileName = SAMPLES.find((sample) => sample.id === this.sampleId())!.template;
    this.busy.set(true);
    try {
      const change = await designer.save();
      if (file === 'template') {
        saveFile(new Blob([change.template as BlobPart], { type: DOCX_MIME }), `${fileName}.docx`);
      } else {
        const json = `${JSON.stringify(change.schema, null, 2)}\n`;
        saveFile(new Blob([json], { type: JSON_MIME }), `${fileName}.schema.json`);
      }
    } catch (error) {
      this.status.set(`O salvamento falhou: ${message(error)}`);
    } finally {
      this.busy.set(false);
    }
  }

  /**
   * Save the template, fill it with the sample data, and export the filled report as PDF in
   * the worker. The PDF shows what the preview shows, in either view.
   */
  protected async downloadPdf() {
    const designer = this.designer();
    if (!designer) return;
    const fileName = SAMPLES.find((sample) => sample.id === this.sampleId())!.template;
    this.busy.set(true);
    this.status.set('Gerando o PDF…');
    try {
      const change = await designer.save();
      const result = await designerWorker.generate({
        template: change.template,
        data: this.sampleData() ?? {},
        schema: change.schema,
      });
      if (!result.ok) {
        this.status.set(`O PDF falhou (${result.phase}): ${result.code}.`);
        return;
      }
      saveFile(new Blob([result.pdf as BlobPart], { type: PDF_MIME }), `${fileName}.pdf`);
      this.status.set(`PDF gerado: ${result.pageCount} página(s).`);
    } catch (error) {
      this.status.set(`O PDF falhou: ${message(error)}`);
    } finally {
      this.busy.set(false);
    }
  }

  protected value(event: Event): string {
    return (event.target as HTMLSelectElement).value;
  }

  protected pickColorMode(event: Event): DocxEditorColorMode {
    return (event.target as HTMLSelectElement).value as DocxEditorColorMode;
  }

  protected onSaved(change: DocxReportTemplateChange) {
    const errors = change.problems.filter((problem) => problem.severity === 'error').length;
    this.errors.set(errors);
    this.status.set(errors === 0 ? 'Modelo salvo.' : `Modelo salvo com ${errors} erro(s).`);
  }
}

interface LoadedSample {
  readonly template: Uint8Array;
  readonly schema: unknown;
  /** The sample data, nested for the template. */
  readonly data: unknown;
}

async function loadSample(sample: DesignerSample): Promise<LoadedSample> {
  const [template, schema, data] = await Promise.all([
    fetchBytes(`report/${sample.template}.docx`),
    fetchJson(`report/${sample.schema}`),
    fetchJson(`report/${sample.data}`),
  ]);
  return {
    template,
    schema,
    data: sample.flat ? await prepareSalesReport(data as FlatSales) : data,
  };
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

function saveFile(blob: Blob, name: string): void {
  const url = URL.createObjectURL(blob);
  const link = document.createElement('a');
  link.href = url;
  link.download = name;
  document.body.append(link);
  link.click();
  link.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}
