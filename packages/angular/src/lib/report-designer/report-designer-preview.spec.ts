// The **Design** / **Preview** switch of `<docx-report-designer>` (`report-template-designer`:
// "Preview with sample data", `angular-report-designer`: "Design and preview switch").
import { ChangeDetectionStrategy, Component, signal, viewChild } from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import { By } from '@angular/platform-browser';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import type { FillTemplateResult } from '@docx-editor.dev/core/template';
import { afterEach, describe, expect, test } from 'vitest';
import { docx } from '../../testing/docx';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import { DocxEditorRootDirective } from '../root.directive';
import {
  defaultDocxReportFiller,
  provideDocxReportFiller,
  type DocxReportFillRequest,
} from '../report/report-filler';
import { DocxReportDesignerComponent } from './report-designer.component';

const field = (tag: string, text: string): string =>
  `<w:p><w:sdt><w:sdtPr><w:tag w:val="${tag}"/><w:text/></w:sdtPr><w:sdtContent>` +
  `<w:r><w:t>${text}</w:t></w:r></w:sdtContent></w:sdt></w:p>`;

const INVOICE = docx(
  '<w:p><w:r><w:t>Invoice</w:t></w:r></w:p>' +
    field('dx:field:company', 'Company') +
    field('dx:field:customer.name', 'Customer')
);

@Component({
  selector: 'spec-report-preview-host',
  imports: [DocxReportDesignerComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-report-designer [template]="template" [sampleData]="sampleData()" />`,
})
class PreviewHost {
  readonly template = INVOICE;
  readonly sampleData = signal<unknown>(undefined);
  readonly designer = viewChild.required(DocxReportDesignerComponent);
}

async function mount(
  sampleData: unknown,
  filler?: (request: DocxReportFillRequest) => Promise<FillTemplateResult>
): Promise<{ fixture: ComponentFixture<PreviewHost>; host: PreviewHost }> {
  configureZoneless(filler ? [provideDocxReportFiller(filler)] : []);
  const fixture = TestBed.createComponent(PreviewHost);
  fixture.componentInstance.sampleData.set(sampleData);
  document.body.append(fixture.nativeElement as HTMLElement);
  await settle(fixture);
  const host = fixture.componentInstance;
  await waitFor(fixture, () => host.designer().state.markers().length === 2);
  return { fixture, host };
}

async function waitFor(
  fixture: ComponentFixture<unknown>,
  condition: () => boolean,
  rounds = 40
): Promise<void> {
  for (let round = 0; round < rounds && !condition(); round += 1) await settle(fixture, 1);
  expect(condition()).toBe(true);
}

/** The engines of the roots in the designer: the design root first, then the preview root. */
function engines(fixture: ComponentFixture<unknown>): DocxEditorInstance[] {
  return fixture.debugElement
    .queryAllNodes(By.directive(DocxEditorRootDirective))
    .map((element) => engineOf(element.injector.get(DocxEditorRootDirective).context.editor()));
}

/** The text of the preview pages. The chrome of the preview editor is not in it. */
function previewText(): string {
  return (
    document.querySelector('[data-testid="docx-report-designer-preview"] .docx-pages')
      ?.textContent ?? ''
  );
}

function previewPages(): HTMLElement {
  return document.querySelector<HTMLElement>(
    '[data-testid="docx-report-designer-preview"] .docx-pages'
  )!;
}

function designEditor(): HTMLElement {
  return document.querySelector<HTMLElement>('.docx-report-designer-editor')!;
}

/** Put the caret at the start of the design document and type "Hi ". */
async function typeInDesign(
  fixture: ComponentFixture<unknown>,
  design: DocxEditorInstance
): Promise<void> {
  const paragraphId = design.surface!.session.paragraphIds()[0]!;
  design.surface!.setSelection({
    anchor: { paragraphId, offset: 0 },
    head: { paragraphId, offset: 0 },
  });
  expect(design.exec({ type: 'insertText', text: 'Hi ' }).ok).toBe(true);
  await settle(fixture);
}

async function openPreview(fixture: ComponentFixture<PreviewHost>): Promise<void> {
  const host = fixture.componentInstance;
  button('docx-report-designer-preview-switch').click();
  await waitFor(fixture, () => host.designer().view() === 'preview');
  await waitFor(fixture, () => previewText().includes('ACME'));
}

function previewRows(): HTMLButtonElement[] {
  return [
    ...document.querySelectorAll<HTMLButtonElement>(
      '.docx-report-problems__button[data-preview="true"]'
    ),
  ];
}

function button(testId: string): HTMLButtonElement {
  return document.querySelector<HTMLButtonElement>(`[data-testid="${testId}"]`)!;
}

describe('docx-report-designer preview', () => {
  afterEach(() => document.body.replaceChildren());

  test('preview opens the filled report in a second, read-only docx-editor', async () => {
    const { fixture } = await mount({ company: 'ACME', customer: { name: 'Ana' } });
    const design = engines(fixture)[0]!;
    await typeInDesign(fixture, design);

    await openPreview(fixture);
    expect(previewText()).toContain('Ana');
    // The edit before the preview is in the filled report.
    expect(previewText()).toContain('Hi Invoice');
    const roots = engines(fixture);
    expect(roots).toHaveLength(2);
    expect(roots[0]).toBe(design);
    await waitFor(fixture, () => roots[1]!.snapshot().isLoading === false);
    expect(roots[1]!.snapshot().editable).toBe(false);
    // The preview is a `<docx-editor>` with no menu bar and only the Problems pane.
    const preview = document.querySelector<HTMLElement>(
      '[data-testid="docx-report-designer-preview"]'
    )!;
    expect(preview.tagName).toBe('DOCX-EDITOR');
    expect(preview.querySelector('[docxEditorMenu]')).toBeNull();
    expect(preview.querySelector('docx-report-problems-pane')).not.toBeNull();
    expect(document.querySelector('docx-report-fields-pane')).toBeNull();
    expect(document.querySelector('docx-report-structure-pane')).toBeNull();
    // The design editor is hidden and inert, with its toolbar.
    expect(designEditor().hidden).toBe(true);
    expect(designEditor().hasAttribute('inert')).toBe(true);
    expect(button('docx-report-designer-preview-switch').getAttribute('aria-pressed')).toBe('true');
  });

  test('return from preview keeps the design state', async () => {
    const { fixture, host } = await mount({ company: 'ACME', customer: { name: 'Ana' } });
    const design = engines(fixture)[0]!;
    await typeInDesign(fixture, design);
    const selection = design.surface!.state().selection;
    const text = design.surface!.session.bodyText();
    await openPreview(fixture);
    let focused = 0;
    const focus = design.focus.bind(design);
    design.focus = (scope) => {
      focused += 1;
      return focus(scope);
    };

    button('docx-report-designer-design').click();
    await settle(fixture);
    expect(host.designer().view()).toBe('design');
    expect(engines(fixture)).toEqual([design]);
    expect(document.querySelector('[data-testid="docx-report-designer-preview"]')).toBeNull();
    expect(designEditor().hidden).toBe(false);
    expect(designEditor().hasAttribute('inert')).toBe(false);
    // Focus goes back to the design document.
    expect(focused).toBe(1);
    // The caret is at the same position, and one undo removes the typed text.
    expect(design.surface!.session.bodyText()).toBe(text);
    expect(design.surface!.state().selection).toEqual(selection);
    expect(design.snapshot().canUndo).toBe(true);
    expect(design.exec({ type: 'undo' }).ok).toBe(true);
    expect(design.surface!.session.bodyText()).toBe(text.replace('Hi ', ''));
  });

  test('a key press in preview does not reach the hidden design editor', async () => {
    const saved: unknown[] = [];
    const { fixture } = await mount({ company: 'ACME', customer: { name: 'Ana' } });
    const designer = fixture.componentInstance.designer();
    designer.templateChange.subscribe((change) => saved.push(change));
    const design = engines(fixture)[0]!;
    const text = design.surface!.session.bodyText();
    expect(design.snapshot().canUndo).toBe(false);
    await openPreview(fixture);
    const nav = designEditor().querySelector<HTMLElement>('.docx-nav')!;
    expect(nav.getAttribute('data-open')).toBe('false');

    const press = (target: Element, init: KeyboardEventInit): void => {
      target.dispatchEvent(
        new KeyboardEvent('keydown', { bubbles: true, cancelable: true, ...init })
      );
    };
    for (const target of [previewPages(), document.body]) {
      press(target, { key: 'a' });
      target.dispatchEvent(
        new InputEvent('beforeinput', {
          inputType: 'insertText',
          data: 'a',
          bubbles: true,
          cancelable: true,
        })
      );
      press(target, { key: 'Backspace' });
      press(target, { key: 'z', ctrlKey: true });
      press(target, { key: 's', ctrlKey: true });
      press(target, { key: 'f', ctrlKey: true });
    }
    await settle(fixture);

    expect(design.surface!.session.bodyText()).toBe(text);
    expect(design.snapshot().canUndo).toBe(false);
    expect(nav.getAttribute('data-open')).toBe('false');
    expect(saved).toEqual([]);
    expect(designer.view()).toBe('preview');
  });

  test('Ctrl+Alt+P switches between design view and preview', async () => {
    const { fixture, host } = await mount({ company: 'ACME', customer: { name: 'Ana' } });
    const frame = document.querySelector<HTMLElement>('[data-testid="docx-report-designer"]')!;
    const press = (init: KeyboardEventInit): KeyboardEvent => {
      const event = new KeyboardEvent('keydown', {
        code: 'KeyP',
        key: 'p',
        bubbles: true,
        cancelable: true,
        ...init,
      });
      frame.dispatchEvent(event);
      return event;
    };
    expect(button('docx-report-designer-preview-switch').getAttribute('aria-keyshortcuts')).toBe(
      'Control+Alt+P'
    );

    // Other keys do nothing.
    press({ altKey: true });
    press({ ctrlKey: true, altKey: true, shiftKey: true });
    await settle(fixture);
    expect(host.designer().view()).toBe('design');

    expect(press({ ctrlKey: true, altKey: true }).defaultPrevented).toBe(true);
    await waitFor(fixture, () => host.designer().view() === 'preview');
    await waitFor(fixture, () => previewText().includes('ACME'));

    // Cmd+Option+P on macOS. The preview pages take no focus, so the key comes from the body.
    const fromBody = new KeyboardEvent('keydown', {
      code: 'KeyP',
      key: 'p',
      metaKey: true,
      altKey: true,
      bubbles: true,
      cancelable: true,
    });
    document.body.dispatchEvent(fromBody);
    expect(fromBody.defaultPrevented).toBe(true);
    await settle(fixture);
    expect(host.designer().view()).toBe('design');

    // A key from an element outside the designer does nothing.
    const outside = document.createElement('input');
    document.body.append(outside);
    outside.dispatchEvent(
      new KeyboardEvent('keydown', { code: 'KeyP', ctrlKey: true, altKey: true, bubbles: true })
    );
    await settle(fixture);
    expect(host.designer().view()).toBe('design');
    expect(document.querySelector('[data-testid="docx-report-designer-preview"]')).toBeNull();
  });

  test('a fill warning links to its marker in design view', async () => {
    const { fixture, host } = await mount({ company: 'ACME' });
    await host.designer().showPreview();
    await settle(fixture);
    expect(host.designer().view()).toBe('preview');
    const rows = previewRows();
    expect(rows.map((row) => [row.dataset['code'], row.textContent])).toEqual([
      [
        'missing-value',
        expect.stringContaining(
          'Preview warning: The sample data has no value for "customer.name".'
        ),
      ],
    ]);

    rows[0]!.click();
    await settle(fixture);
    expect(host.designer().view()).toBe('design');
    const design = engines(fixture)[0]!;
    const marker = host
      .designer()
      .state.markers()
      .find((entry) => entry.path === 'customer.name')!;
    expect(design.surface!.state().selection).toEqual(marker.selection);
    // The warning stays after the return, until the next preview.
    expect(previewRows()).toHaveLength(1);
  });

  test('with no sample data the preview fills an empty object and warns for each field', async () => {
    const requests: DocxReportFillRequest[] = [];
    const { fixture, host } = await mount(undefined, (request) => {
      requests.push(request);
      return defaultDocxReportFiller(request);
    });
    await host.designer().showPreview();
    await settle(fixture);
    expect(requests.map((request) => request.data)).toEqual([{}]);
    expect(host.designer().view()).toBe('preview');
    expect(
      host
        .designer()
        .preview.warnings()
        .map((warning) => [warning.code, warning.path])
    ).toEqual([
      ['missing-value', 'company'],
      ['missing-value', 'customer.name'],
    ]);
    await waitFor(fixture, () => previewText().includes('Invoice'));
    expect(previewText()).not.toContain('Company');
    expect(previewText()).not.toContain('Customer');
    expect(button('docx-report-designer-status').textContent).toContain(
      'Add sample data to see a preview.'
    );
  });

  test('preview runs through the provided filler with the template bytes', async () => {
    const requests: DocxReportFillRequest[] = [];
    const { fixture, host } = await mount({ company: 'ACME' }, (request) => {
      requests.push(request);
      return defaultDocxReportFiller(request);
    });
    await host.designer().showPreview();
    await settle(fixture);
    expect(requests).toHaveLength(1);
    expect(requests[0]!.template).toBeInstanceOf(Uint8Array);
    expect(requests[0]!.data).toEqual({ company: 'ACME' });
    expect(requests[0]!.schema).toBeUndefined();
    expect(host.designer().view()).toBe('preview');
  });

  test('a refused fill shows its rejection code and stays in design view', async () => {
    const { fixture, host } = await mount({ company: 'ACME' }, () =>
      Promise.resolve({ ok: false, code: 'limit-exceeded', detail: 'too many rows' })
    );
    await host.designer().showPreview();
    await settle(fixture);
    expect(host.designer().view()).toBe('design');
    const failure = button('docx-report-designer-failure');
    expect(failure.dataset['code']).toBe('limit-exceeded');
    expect(failure.textContent).toContain('The preview could not be created: limit-exceeded');
    expect(engines(fixture)).toHaveLength(1);
    expect(document.querySelector('docx-report-fields-pane')).not.toBeNull();
  });

  test('cancel aborts the running fill through its signal and stays in design view', async () => {
    let signal: AbortSignal | null = null;
    const { fixture, host } = await mount({ company: 'ACME' }, (request) => {
      signal = request.signal;
      return new Promise<FillTemplateResult>((_resolve, reject) => {
        request.signal.addEventListener('abort', () =>
          reject(Object.assign(new Error('aborted'), { name: 'AbortError' }))
        );
      });
    });
    const opened = host.designer().showPreview();
    await waitFor(fixture, () => signal !== null);
    await settle(fixture, 1);
    expect(host.designer().preview.pending()).toBe(true);
    expect(button('docx-report-designer-status').textContent).toContain('Creating the preview');

    button('docx-report-designer-cancel').click();
    await opened;
    await settle(fixture);
    expect(signal!.aborted).toBe(true);
    expect(host.designer().preview.pending()).toBe(false);
    expect(host.designer().view()).toBe('design');
    expect(document.querySelector('[data-testid="docx-report-designer-cancel"]')).toBeNull();
    expect(document.querySelector('[data-testid="docx-report-designer-failure"]')).toBeNull();
  });
});
