// The report inputs of <docx-editor> (`template-report-generation` task 6.2): one spec per
// scenario of "Fill a report from component inputs" and "New data fills the report again".
import { ChangeDetectionStrategy, Component, signal, viewChild } from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import {
  attachRows,
  groupRows,
  type DataRecord,
  type DataResult,
  type FillTemplateResult,
} from '@docx-editor.dev/core/template';
import { docx, paragraph } from '../../testing/docx';
import { configureZoneless, engineOf, settle, typeText } from '../../testing/harness';
import { DocxEditorComponent } from '../docx-editor.component';
import type { DocxReportFailure, DocxReportFilledEvent } from './report-fill';
import {
  provideDocxReportFiller,
  type DocxReportFillRequest,
  type DocxReportOptions,
} from './report-filler';

@Component({
  selector: 'report-fill-spec-host',
  imports: [DocxEditorComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `
    <docx-editor
      [document]="document()"
      [template]="template()"
      [reportData]="data()"
      [reportSchema]="schema()"
      [reportOptions]="options()"
      (reportFilled)="filled.push($event)"
      (reportFailed)="failed.push($event)"
    />
  `,
})
class ReportHostComponent {
  readonly document = signal<Uint8Array | undefined>(undefined);
  readonly template = signal<Uint8Array | undefined>(undefined);
  readonly data = signal<unknown>(undefined);
  readonly schema = signal<unknown>(undefined);
  readonly options = signal<DocxReportOptions | undefined>(undefined);
  readonly filled: DocxReportFilledEvent[] = [];
  readonly failed: DocxReportFailure[] = [];
  readonly packaged = viewChild.required(DocxEditorComponent);
  editor(): DocxEditorInstance {
    return engineOf(this.packaged().getEditor());
  }
  text(): string {
    return this.editor().surface!.session.bodyText();
  }
}

/** A fixture of the core template tests. `node:fs` loads at run time, where specs run in Node. */
async function readFixture(name: string): Promise<Uint8Array> {
  const fs = (await import(/* @vite-ignore */ ['node', 'fs'].join(':'))) as {
    readFileSync(path: string): Uint8Array;
  };
  const cwd = (globalThis as unknown as { process: { cwd(): string } }).process.cwd();
  const base = cwd.replaceAll('\\', '/').replace(/\/packages\/angular\/?$/, '');
  return new Uint8Array(
    fs.readFileSync(`${base}/packages/core/src/template/__tests__/fixtures/${name}`)
  );
}

async function readJson(name: string): Promise<DataRecord> {
  return JSON.parse(new TextDecoder().decode(await readFixture(name))) as DataRecord;
}

function unwrap<T>(result: DataResult<T>): T {
  if (!result.ok) throw new Error(`refused: ${result.code}`);
  return result.data;
}

/** The fixture data as the API gives it: products under sales, sales by date. */
async function salesData(): Promise<DataRecord> {
  const json = await readJson('sales-by-date.json');
  const sales = unwrap(attachRows(json.vendas, json.produtos, { on: 'VENDA_ID', as: 'produtos' }));
  const grouped = unwrap(
    groupRows(sales, {
      groups: [{ by: 'DTACOMP', as: 'dias' }],
      items: 'vendas',
      sum: ['QTD', 'TOTAL'],
    })
  );
  return { ...json, ...grouped };
}

/** A filler that answers each request with a one-paragraph report of `data.name`. */
interface PlainFiller {
  readonly requests: DocxReportFillRequest[];
  /** Resolve request `index`. */
  resolve(index: number): void;
}

function plainFiller(auto: boolean): PlainFiller {
  const requests: DocxReportFillRequest[] = [];
  const pending: Array<() => void> = [];
  const filler = (request: DocxReportFillRequest): Promise<FillTemplateResult> => {
    requests.push(request);
    return new Promise((resolve) => {
      const answer = () =>
        resolve({
          ok: true,
          bytes: docx(paragraph(`report ${(request.data as { name: string }).name}`)),
          warnings: [],
        });
      if (auto) answer();
      else pending.push(answer);
    });
  };
  configureZoneless([provideDocxReportFiller(filler)]);
  return { requests, resolve: (index) => pending[index]!() };
}

async function mount(
  setup: (host: ReportHostComponent) => void
): Promise<{ fixture: ComponentFixture<ReportHostComponent>; host: ReportHostComponent }> {
  const fixture = TestBed.createComponent(ReportHostComponent);
  setup(fixture.componentInstance);
  await settle(fixture, 8);
  return { fixture, host: fixture.componentInstance };
}

const TEMPLATE = docx(paragraph('{{ name }}'));

describe('<docx-editor> report inputs', () => {
  it('fills the sales template from API data and emits the warnings once', async () => {
    configureZoneless();
    const template = await readFixture('template-sales-by-date.docx');
    const schema = await readJson('sales-by-date.schema.json');
    const data = await salesData();
    const { fixture, host } = await mount((h) => {
      h.template.set(template);
      h.schema.set(schema);
      h.data.set(data);
    });
    const text = host.text();
    expect(text).toContain('Data: 06/11/2026');
    expect(text).toContain('Data: 09/11/2026');
    expect(text.split('Vendas no dia: ')).toHaveLength(3);
    expect(text).toContain('Total geral: 9 vendas');
    expect(text).not.toContain('{{');
    expect(host.filled).toHaveLength(1);
    expect(Array.isArray(host.filled[0]!.warnings)).toBe(true);
    expect(host.failed).toEqual([]);
    fixture.destroy();
  });

  it('waits in the loading state while the template has no data', async () => {
    const filler = plainFiller(true);
    const { fixture, host } = await mount((h) => h.template.set(TEMPLATE));
    expect(filler.requests).toEqual([]);
    const element = fixture.nativeElement as HTMLElement;
    expect(element.querySelector('.docx-editor__loading')).not.toBeNull();
    expect(host.filled).toEqual([]);
    fixture.destroy();
  });

  it('shows the filled report, not the document, when both are set', async () => {
    plainFiller(true);
    const { fixture, host } = await mount((h) => {
      h.document.set(docx(paragraph('plain document')));
      h.template.set(TEMPLATE);
      h.data.set({ name: 'one' });
    });
    expect(host.text()).toContain('report one');
    expect(host.text()).not.toContain('plain document');
    fixture.destroy();
  });

  it('fills again for new data and drops the edits of the previous report', async () => {
    const filler = plainFiller(true);
    const { fixture, host } = await mount((h) => {
      h.template.set(TEMPLATE);
      h.data.set({ name: 'one' });
    });
    typeText(host.editor(), 'edit ');
    expect(host.text()).toContain('edit report one');
    host.data.set({ name: 'two' });
    await settle(fixture, 8);
    expect(filler.requests).toHaveLength(2);
    expect(host.text()).toContain('report two');
    expect(host.text()).not.toContain('edit');
    expect(host.filled).toHaveLength(2);
    fixture.destroy();
  });

  it('aborts the first of two close fills and opens only the second', async () => {
    const filler = plainFiller(false);
    const { fixture, host } = await mount((h) => {
      h.template.set(TEMPLATE);
      h.data.set({ name: 'first' });
    });
    host.data.set({ name: 'second' });
    await settle(fixture, 2);
    expect(filler.requests).toHaveLength(2);
    expect(filler.requests[0]!.signal.aborted).toBe(true);
    expect(filler.requests[1]!.signal.aborted).toBe(false);
    filler.resolve(1);
    await settle(fixture, 8);
    filler.resolve(0);
    await settle(fixture, 4);
    expect(host.text()).toContain('report second');
    expect(host.text()).not.toContain('first');
    expect(host.filled).toHaveLength(1);
    fixture.destroy();
  });
});
