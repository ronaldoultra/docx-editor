// The "Report designer" example. The page opens the "Sales by date" template in
// `<docx-report-designer>`, with the sample data of `sales-by-date.json` nested by `groupRows`
// and `attachRows`, and with `sales-by-date.schema.json`. The preview fills the template in the
// report Web Worker through `provideDocxReportFiller()`. The page downloads the template and the
// schema that `save()` returns.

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
const FILE_NAME = 'template-sales-by-date';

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
      <button type="button" data-testid="designer-sample" (click)="openSample()">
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
  protected readonly status = signal('Carregando o modelo…');
  /** The number of `error` problems of the last save, for the browser tests. */
  protected readonly errors = signal<number | null>(null);

  private readonly designer = viewChild(DocxReportDesignerComponent);
  /** The sample template and schema, kept to open them again. */
  private sample: { template: Uint8Array; schema: unknown } | null = null;

  constructor() {
    inject(DestroyRef).onDestroy(() => designerWorker.dispose());
    void this.load();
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

  /** Open the sample template and its schema again. */
  protected openSample() {
    if (!this.sample) return;
    this.schema.set(this.sample.schema);
    // A new reference, so the designer opens the template again.
    this.template.set(this.sample.template.slice());
    this.errors.set(null);
    this.status.set('Modelo de exemplo.');
  }

  /** Save the template, then download the DOCX or the schema JSON. */
  protected async download(file: 'template' | 'schema') {
    const designer = this.designer();
    if (!designer) return;
    this.busy.set(true);
    try {
      const change = await designer.save();
      if (file === 'template') {
        saveFile(new Blob([change.template as BlobPart], { type: DOCX_MIME }), `${FILE_NAME}.docx`);
      } else {
        const json = `${JSON.stringify(change.schema, null, 2)}\n`;
        saveFile(new Blob([json], { type: JSON_MIME }), `${FILE_NAME}.schema.json`);
      }
    } catch (error) {
      this.status.set(`O salvamento falhou: ${message(error)}`);
    } finally {
      this.busy.set(false);
    }
  }

  protected pickColorMode(event: Event): DocxEditorColorMode {
    return (event.target as HTMLSelectElement).value as DocxEditorColorMode;
  }

  protected onSaved(change: DocxReportTemplateChange) {
    const errors = change.problems.filter((problem) => problem.severity === 'error').length;
    this.errors.set(errors);
    this.status.set(errors === 0 ? 'Modelo salvo.' : `Modelo salvo com ${errors} erro(s).`);
  }

  private async load() {
    try {
      const [template, schema, flat] = await Promise.all([
        fetchBytes('report/template-sales-by-date.docx'),
        fetchJson('report/sales-by-date.schema.json'),
        fetchJson('report/sales-by-date.json'),
      ]);
      this.sampleData.set(await prepareSalesReport(flat as FlatSales));
      this.sample = { template, schema };
      this.schema.set(schema);
      this.template.set(template.slice());
      this.ready.set(true);
      this.status.set('Modelo de exemplo.');
    } catch (error) {
      this.status.set(`O modelo não carregou: ${message(error)}`);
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
