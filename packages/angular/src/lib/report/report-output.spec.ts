// The report failure, editing, and output claims of <docx-editor> (`template-report-generation`
// tasks 6.3 and 6.4): a strict fill with a missing value, an edit with one undo and a save, a
// host without `template`, and a zoneless host.
import { ChangeDetectionStrategy, Component, NgZone, signal, viewChild } from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { strFromU8, unzipSync } from 'fflate';
import { docx, paragraph } from '../../testing/docx';
import { configureZoneless, engineOf, settle, typeText } from '../../testing/harness';
import { DocxEditorComponent } from '../docx-editor.component';
import type { DocxReportFailure, DocxReportFilledEvent } from './report-fill';
import { provideDocxReportFiller, type DocxReportOptions } from './report-filler';

@Component({
  selector: 'report-output-spec-host',
  imports: [DocxEditorComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `
    <docx-editor
      [document]="document()"
      [template]="template()"
      [reportData]="data()"
      [reportOptions]="options()"
      (reportFilled)="onFilled($event)"
      (reportFailed)="failed.push($event)"
    />
  `,
})
class ReportOutputHostComponent {
  readonly document = signal<Uint8Array | undefined>(undefined);
  readonly template = signal<Uint8Array | undefined>(undefined);
  readonly data = signal<unknown>(undefined);
  readonly options = signal<DocxReportOptions | undefined>(undefined);
  readonly filled: DocxReportFilledEvent[] = [];
  readonly failed: DocxReportFailure[] = [];
  readonly packaged = viewChild.required(DocxEditorComponent);
  onFilled(event: DocxReportFilledEvent): void {
    this.filled.push(event);
  }
  editor(): DocxEditorInstance {
    return engineOf(this.packaged().getEditor());
  }
  text(): string {
    return this.editor().surface!.session.bodyText();
  }
}

/** A template with one keyword in the first paragraph and one dx:field below it. */
const TEMPLATE = docx(
  paragraph('Customer: {{ customer.name }}') +
    '<w:sdt><w:sdtPr><w:tag w:val="dx:field:customer.phone"/></w:sdtPr><w:sdtContent>' +
    paragraph('phone') +
    '</w:sdtContent></w:sdt>'
);

const DIALOG = '[data-docx-dialog="openFailure"]';

async function mount(setup: (host: ReportOutputHostComponent) => void): Promise<{
  fixture: ComponentFixture<ReportOutputHostComponent>;
  host: ReportOutputHostComponent;
}> {
  const fixture = TestBed.createComponent(ReportOutputHostComponent);
  document.body.append(fixture.nativeElement as HTMLElement);
  setup(fixture.componentInstance);
  await settle(fixture, 8);
  return { fixture, host: fixture.componentInstance };
}

function documentXml(bytes: ArrayBuffer): string {
  return strFromU8(unzipSync(new Uint8Array(bytes))['word/document.xml']!);
}

describe('<docx-editor> report failure and output', () => {
  afterEach(() => document.body.replaceChildren());

  it('shows a strict fill with a missing value in the open-failure state', async () => {
    configureZoneless();
    const { fixture, host } = await mount((h) => {
      h.template.set(TEMPLATE);
      h.options.set({ strict: true });
      h.data.set({ customer: { name: 'Ana' } });
    });
    expect(host.failed).toHaveLength(1);
    expect(host.failed[0]).toMatchObject({ ok: false, code: 'missing-value' });
    expect(host.filled).toEqual([]);
    const dialog = document.querySelector<HTMLElement>(DIALOG);
    expect(dialog).not.toBeNull();
    expect(dialog!.textContent).toContain('The report could not be created');
    expect(dialog!.textContent).toContain('Error code: missing-value');
    fixture.destroy();
  });

  it('types in a filled report, saves the edit with the data, and undoes it in one step', async () => {
    configureZoneless();
    const { fixture, host } = await mount((h) => {
      h.template.set(TEMPLATE);
      h.data.set({ customer: { name: 'Ana', phone: '555-0100' } });
    });
    const editor = host.editor();
    expect(host.filled).toHaveLength(1);
    expect(editor.snapshot().canUndo).toBe(false);
    expect(host.text()).toContain('Customer: Ana');
    expect(host.text()).not.toContain('{{');

    typeText(editor, 'Note ');
    await settle(fixture);
    const xml = documentXml(await host.packaged().save());
    expect(xml).toContain('Note ');
    expect(xml).toContain('Ana');
    expect(xml).toContain('555-0100');
    expect(xml).not.toContain('dx:');

    expect(editor.exec({ type: 'undo' })).toMatchObject({ ok: true });
    await settle(fixture);
    expect(host.text()).not.toContain('Note');
    expect(host.text()).toContain('Customer: Ana');
    expect(host.text()).toContain('555-0100');
    fixture.destroy();
  });

  it('does not call the filler for a host without template', async () => {
    const filler = vi.fn();
    configureZoneless([provideDocxReportFiller(filler)]);
    const { fixture, host } = await mount((h) => {
      h.document.set(docx(paragraph('plain document')));
      h.data.set({ customer: { name: 'Ana' } });
    });
    expect(host.text()).toContain('plain document');
    expect(filler).not.toHaveBeenCalled();
    expect(host.filled).toEqual([]);
    fixture.destroy();
  });

  it('fills and emits reportFilled in a zoneless host', async () => {
    configureZoneless();
    expect(NgZone.isInAngularZone()).toBe(false);
    const { fixture, host } = await mount((h) => {
      h.template.set(TEMPLATE);
      h.data.set({ customer: { name: 'Bruno', phone: '555-0199' } });
    });
    expect(host.filled).toHaveLength(1);
    expect(host.text()).toContain('Customer: Bruno');
    expect(
      (fixture.nativeElement as HTMLElement).querySelector('.docx-editor__loading')
    ).toBeNull();
    fixture.destroy();
  });
});
