// The marker inspector of `<docx-report-designer>` (`angular-report-designer`: "Marker
// inspector").
import { ChangeDetectionStrategy, Component, viewChild } from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import type { DocxEditorInstance, TemplateOutlineEntry } from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import { DocxReportDesignerComponent } from './report-designer.component';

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

const SALES = await readFixture('template-sales-by-date.docx');
const SALES_SCHEMA = JSON.parse(
  new TextDecoder().decode(await readFixture('sales-by-date.schema.json'))
) as unknown;

@Component({
  selector: 'spec-report-marker-inspector-host',
  imports: [DocxReportDesignerComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-report-designer [template]="template" [schema]="schema" />`,
})
class InspectorHost {
  readonly template = SALES;
  readonly schema = SALES_SCHEMA;
  readonly designer = viewChild.required(DocxReportDesignerComponent);
}

async function waitFor(
  fixture: ComponentFixture<unknown>,
  condition: () => boolean,
  rounds = 40
): Promise<void> {
  for (let round = 0; round < rounds && !condition(); round += 1) await settle(fixture, 1);
  expect(condition()).toBe(true);
}

interface Mounted {
  readonly fixture: ComponentFixture<InspectorHost>;
  readonly host: InspectorHost;
  readonly editor: DocxEditorInstance;
}

async function mount(): Promise<Mounted> {
  const fixture = TestBed.createComponent(InspectorHost);
  document.body.append(fixture.nativeElement as HTMLElement);
  await settle(fixture);
  const host = fixture.componentInstance;
  await waitFor(
    fixture,
    () => host.designer().state.markers().length > 0 && host.designer().state.schemaRead() !== null
  );
  await settle(fixture);
  const editor = engineOf(
    (host.designer() as unknown as { root(): { context: { editor(): DocxEditorInstance } } })
      .root()
      .context.editor()
  );
  return { fixture, host, editor };
}

function marker(host: InspectorHost, kind: string, path: string): TemplateOutlineEntry {
  const found = host
    .designer()
    .state.markers()
    .find((entry) => entry.kind === kind && entry.path === path);
  if (!found) throw new Error(`no marker ${kind} ${path}`);
  return found;
}

/** Put the caret one character inside a marker's content. */
async function caretIn(mounted: Mounted, kind: string, path: string): Promise<void> {
  const { anchor } = marker(mounted.host, kind, path).selection!;
  const point = { paragraphId: anchor.paragraphId, offset: anchor.offset + 1 };
  mounted.editor.surface!.setSelection({ anchor: point, head: point });
  await settle(mounted.fixture);
}

function inspector(): HTMLElement {
  return document.querySelector<HTMLElement>('[data-testid=docx-report-marker-inspector]')!;
}

function control<T extends HTMLElement>(name: string): T {
  const found = inspector().querySelector<T>(`[data-testid=docx-report-inspector-${name}]`);
  if (!found) throw new Error(`no inspector control ${name}`);
  return found;
}

async function change(
  fixture: ComponentFixture<unknown>,
  target: HTMLInputElement | HTMLSelectElement,
  value: string
): Promise<void> {
  target.value = value;
  target.dispatchEvent(new Event('change', { bubbles: true }));
  await settle(fixture);
}

function status(): string {
  return control('status').textContent!.trim();
}

function fieldOf(host: InspectorHost, key: string): unknown {
  return host.designer().state.schema().fields[key];
}

describe('docx-report-designer marker inspector', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('shows the kind, the path, and the format of the marker at the caret', async () => {
    const mounted = await mount();
    await caretIn(mounted, 'field', 'DTACOMP');
    expect(control<HTMLSelectElement>('kind').value).toBe('field');
    expect(control<HTMLInputElement>('path').value).toBe('DTACOMP');
    expect(inspector().textContent).toContain('dias[].DTACOMP');
    expect(control<HTMLSelectElement>('type').value).toBe('date');
    expect(control<HTMLInputElement>('pattern').value).toBe('dd/MM/yyyy');
  });

  test('says so when the caret is in no marker', async () => {
    const mounted = await mount();
    const paragraphId = mounted.editor.surface!.session.paragraphIds()[0]!;
    const point = { paragraphId, offset: 0 };
    mounted.editor.surface!.setSelection({ anchor: point, head: point });
    await settle(mounted.fixture);
    expect(mounted.host.designer().state.markerAtCaret()).toBeNull();
    expect(inspector().textContent).toContain('Select a marker to see its properties.');
  });

  test('a list band shows its kinds and no format', async () => {
    const mounted = await mount();
    // The date row text before the DTACOMP field sits in the dias band only.
    const { anchor } = marker(mounted.host, 'field', 'DTACOMP').selection!;
    const point = { paragraphId: anchor.paragraphId, offset: 1 };
    mounted.editor.surface!.setSelection({ anchor: point, head: point });
    await settle(mounted.fixture);
    expect(control<HTMLSelectElement>('kind').value).toBe('list');
    expect(control<HTMLInputElement>('path').value).toBe('dias');
    const kinds = [...control<HTMLSelectElement>('kind').options].map((option) => option.value);
    expect(kinds).toEqual(['list', 'if', 'unless']);
    expect(inspector().textContent).toContain('This kind of marker has no format.');
  });

  test('edits the path of the marker', async () => {
    const mounted = await mount();
    await caretIn(mounted, 'field', 'CLIENTE');
    await change(mounted.fixture, control<HTMLInputElement>('path'), 'NOME');
    expect(status()).toBe('');
    expect(marker(mounted.host, 'field', 'NOME').scope).toBe('dias[].vendas[]');
    expect(
      mounted.host
        .designer()
        .state.markers()
        .some((entry) => entry.path === 'CLIENTE')
    ).toBe(false);
  });

  test('edits the kind of the marker', async () => {
    const mounted = await mount();
    const { anchor } = marker(mounted.host, 'field', 'DTACOMP').selection!;
    const point = { paragraphId: anchor.paragraphId, offset: 1 };
    mounted.editor.surface!.setSelection({ anchor: point, head: point });
    await settle(mounted.fixture);
    await change(mounted.fixture, control<HTMLSelectElement>('kind'), 'unless');
    expect(status()).toBe('');
    expect(marker(mounted.host, 'unless', 'dias').level).toBe('row');
    expect(control<HTMLSelectElement>('kind').value).toBe('unless');
  });

  test('a kind that the control does not allow is refused', async () => {
    const mounted = await mount();
    await caretIn(mounted, 'field', 'CLIENTE');
    const kinds = [...control<HTMLSelectElement>('kind').options].map((option) => option.value);
    expect(kinds).toEqual(['field', 'if', 'unless', 'image']);
    // A plain text field control cannot hold a condition.
    await change(mounted.fixture, control<HTMLSelectElement>('kind'), 'if');
    expect(status()).toBe('This marker does not fit the selection.');
    expect(control<HTMLSelectElement>('kind').value).toBe('field');
    expect(marker(mounted.host, 'field', 'CLIENTE')).toBeDefined();
  });

  test('edits the type, decimals, and currency of the format', async () => {
    const mounted = await mount();
    await caretIn(mounted, 'field', 'QTD');
    const key = 'dias[].vendas[].QTD';
    expect(fieldOf(mounted.host, key)).toEqual({ type: 'number', decimals: 0 });

    await change(mounted.fixture, control<HTMLSelectElement>('type'), 'currency');
    expect(fieldOf(mounted.host, key)).toEqual({ type: 'currency', decimals: 0, currency: 'USD' });
    await change(mounted.fixture, control<HTMLInputElement>('currency'), 'BRL');
    await change(mounted.fixture, control<HTMLInputElement>('decimals'), '2');
    expect(fieldOf(mounted.host, key)).toEqual({ type: 'currency', decimals: 2, currency: 'BRL' });

    await change(mounted.fixture, control<HTMLInputElement>('decimals'), '');
    expect(fieldOf(mounted.host, key)).toEqual({ type: 'currency', currency: 'BRL' });
    await change(mounted.fixture, control<HTMLSelectElement>('type'), '');
    expect(fieldOf(mounted.host, key)).toBeUndefined();
  });

  test('edits the boolean labels of the format', async () => {
    const mounted = await mount();
    await caretIn(mounted, 'field', 'VENDEDOR');
    const key = 'dias[].vendas[].VENDEDOR';
    await change(mounted.fixture, control<HTMLSelectElement>('type'), 'boolean');
    await change(mounted.fixture, control<HTMLInputElement>('trueLabel'), 'Sim');
    await change(mounted.fixture, control<HTMLInputElement>('falseLabel'), 'Não');
    expect(fieldOf(mounted.host, key)).toEqual({
      type: 'boolean',
      trueLabel: 'Sim',
      falseLabel: 'Não',
    });
  });

  test('Bad date pattern: the error shows and the schema keeps the previous pattern', async () => {
    const mounted = await mount();
    await caretIn(mounted, 'field', 'DTACOMP');
    const before = mounted.host.designer().state.schema();
    const pattern = control<HTMLInputElement>('pattern');
    await change(mounted.fixture, pattern, 'dd/QQ/yyyy');
    expect(status()).toBe('The schema was not changed: the date pattern is not valid');
    expect(mounted.host.designer().state.schema()).toBe(before);
    expect(fieldOf(mounted.host, 'dias[].DTACOMP')).toEqual({
      type: 'date',
      pattern: 'dd/MM/yyyy',
    });
    // The typed text stays, so that the person can correct it.
    expect(pattern.value).toBe('dd/QQ/yyyy');
    await change(mounted.fixture, pattern, 'yyyy-MM-dd');
    expect(status()).toBe('');
    expect(fieldOf(mounted.host, 'dias[].DTACOMP')).toEqual({
      type: 'date',
      pattern: 'yyyy-MM-dd',
    });
  });

  test('a refused path shows the reason', async () => {
    const mounted = await mount();
    await caretIn(mounted, 'field', 'CLIENTE');
    await change(mounted.fixture, control<HTMLInputElement>('path'), 'a}}b');
    expect(status()).toBe('The data path is not valid.');
    expect(marker(mounted.host, 'field', 'CLIENTE')).toBeDefined();
  });

  describe('conditions and aggregates', () => {
    const tagOf = (host: InspectorHost, kind: string, path: string) => marker(host, kind, path).tag;

    test('threshold from the inspector (spec scenario "Threshold from the inspector")', async () => {
      const mounted = await mount();
      const { fixture, host } = mounted;
      await caretIn(mounted, 'unless', 'dias');
      expect(control<HTMLSelectElement>('operator').value).toBe('');
      expect(control<HTMLInputElement>('value').disabled).toBe(true);

      // An operator with no value waits for the value.
      await change(fixture, control<HTMLSelectElement>('operator'), '<');
      expect(tagOf(host, 'unless', 'dias')).toBe('dx:unless:dias');
      expect(control<HTMLInputElement>('value').disabled).toBe(false);

      await change(fixture, control<HTMLInputElement>('value'), '0');
      expect(tagOf(host, 'unless', 'dias')).toBe('dx:unless:dias<0');
      expect(control<HTMLSelectElement>('operator').value).toBe('<');
      expect(control<HTMLInputElement>('value').value).toBe('0');
      expect(status()).toBe('');

      // A new operator keeps the value.
      await change(fixture, control<HTMLSelectElement>('operator'), '>=');
      expect(tagOf(host, 'unless', 'dias')).toBe('dx:unless:dias>=0');

      // "is true" takes the comparison away.
      await change(fixture, control<HTMLSelectElement>('operator'), '');
      expect(tagOf(host, 'unless', 'dias')).toBe('dx:unless:dias');
    });

    test('unclosed string (spec scenario "Unclosed string")', async () => {
      const mounted = await mount();
      const { fixture, host } = mounted;
      await caretIn(mounted, 'unless', 'dias');
      await change(fixture, control<HTMLSelectElement>('operator'), '=');
      await change(fixture, control<HTMLInputElement>('value'), '"ABERTA');
      expect(tagOf(host, 'unless', 'dias')).toBe('dx:unless:dias');
      expect(status()).toBe('The comparison was not changed: close the text with a double quote');
      // The refused value stays, and a new operator reads it.
      expect(control<HTMLInputElement>('value').value).toBe('"ABERTA');
      await change(fixture, control<HTMLInputElement>('value'), '"A"');
      expect(tagOf(host, 'unless', 'dias')).toBe('dx:unless:dias="A"');
      // An ordered test needs a number.
      await change(fixture, control<HTMLSelectElement>('operator'), '>');
      expect(tagOf(host, 'unless', 'dias')).toBe('dx:unless:dias="A"');
      expect(status()).toContain('this test needs a number');
    });

    test('a field has no test', async () => {
      const mounted = await mount();
      await caretIn(mounted, 'field', 'DTACOMP');
      expect(inspector().querySelector('[data-testid=docx-report-inspector-operator]')).toBeNull();
    });

    test('an aggregate marker changes its aggregate kind', async () => {
      const mounted = await mount();
      const { fixture, host, editor } = mounted;
      const paragraphId = editor.surface!.session.paragraphIds()[0]!;
      const point = { paragraphId, offset: 0 };
      editor.surface!.setSelection({ anchor: point, head: point });
      await settle(fixture);
      expect(host.designer().state.placeMarker('sum', 'dias[].vendas[].TOTAL').ok).toBe(true);
      await settle(fixture);
      const sum = marker(host, 'sum', 'dias.vendas.TOTAL');
      host.designer().state.selectMarker(sum);
      await settle(fixture);
      const kind = control<HTMLSelectElement>('kind');
      expect(kind.value).toBe('sum');
      expect([...kind.options].map((option) => option.textContent!.trim())).toEqual([
        'Sum',
        'Count',
        'Average',
        'Minimum',
        'Maximum',
      ]);
      await change(fixture, kind, 'max');
      expect(marker(host, 'max', 'dias.vendas.TOTAL').tag).toBe('dx:max:dias.vendas.TOTAL');
    });
  });

  describe('issue time', () => {
    /** Insert `dx:sys:now` at the start of the first body paragraph, and put the caret in it. */
    async function issueTime(): Promise<Mounted> {
      const mounted = await mount();
      const state = mounted.host.designer().state;
      const paragraphId = mounted.editor.surface!.session.paragraphIds()[0]!;
      const point = { paragraphId, offset: 0 };
      mounted.editor.surface!.setSelection({ anchor: point, head: point });
      expect(state.placeSystemField('now')).toMatchObject({ ok: true });
      await waitFor(mounted.fixture, () => state.markers().some((entry) => entry.kind === 'sys'));
      await caretIn(mounted, 'sys', 'now');
      return mounted;
    }

    test('shows the issue time with its pattern editor', async () => {
      const mounted = await issueTime();
      const kind = control<HTMLSelectElement>('kind');
      expect([...kind.options].map((option) => option.textContent!.trim())).toEqual(['System']);
      expect(control<HTMLInputElement>('path').readOnly).toBe(true);
      expect(inspector().textContent).toContain('Schema field @now');
      // The sales schema gives `@now` its pattern; the placeholder shows the default pattern.
      const pattern = control<HTMLInputElement>('now-pattern');
      expect(pattern.value).toBe('dd/MM/yyyy HH:mm');
      expect(pattern.placeholder).toBe('dd/MM/yyyy HH:mm');
      expect(inspector().querySelector('[data-testid=docx-report-inspector-type]')).toBeNull();
      expect(mounted.host.designer().state.markerAtCaret()?.kind).toBe('sys');
    });

    test('edits the @now pattern (spec scenario "Custom pattern")', async () => {
      const mounted = await issueTime();
      const pattern = control<HTMLInputElement>('now-pattern');
      await change(mounted.fixture, pattern, ' yyyy-MM-dd ');
      expect(status()).toBe('');
      expect(fieldOf(mounted.host, '@now')).toEqual({ type: 'date', pattern: 'yyyy-MM-dd' });
      expect(pattern.value).toBe('yyyy-MM-dd');
      // A bad pattern shows the error and keeps the schema.
      const before = mounted.host.designer().state.schema();
      await change(mounted.fixture, pattern, 'QQ');
      expect(status()).toBe('The schema was not changed: the date pattern is not valid');
      expect(mounted.host.designer().state.schema()).toBe(before);
      // An empty pattern drops the key, so the default pattern applies.
      await change(mounted.fixture, pattern, '');
      expect(status()).toBe('');
      expect(fieldOf(mounted.host, '@now')).toBeUndefined();
    });
  });
});
