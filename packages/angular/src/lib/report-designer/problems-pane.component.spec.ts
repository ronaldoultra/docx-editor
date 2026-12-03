// The **Problems** pane of `<docx-report-designer>` (`angular-report-designer`: "Problems pane").
import { ChangeDetectionStrategy, Component, signal, viewChild } from '@angular/core';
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

@Component({
  selector: 'spec-report-problems-pane-host',
  imports: [DocxReportDesignerComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-report-designer [template]="template()" [schema]="schema()" />`,
})
class ProblemsHost {
  readonly template = signal<Uint8Array | undefined>(SALES);
  readonly schema = signal<unknown>(undefined);
  readonly designer = viewChild.required(DocxReportDesignerComponent);
}

/** The validation waits 500 ms for a quiet time; one round is about 20 ms. */
async function waitFor(
  fixture: ComponentFixture<unknown>,
  condition: () => boolean,
  rounds = 80
): Promise<void> {
  for (let round = 0; round < rounds && !condition(); round += 1) await settle(fixture, 1);
  expect(condition()).toBe(true);
}

async function mount(): Promise<{
  fixture: ComponentFixture<ProblemsHost>;
  host: ProblemsHost;
  editor: DocxEditorInstance;
}> {
  const fixture = TestBed.createComponent(ProblemsHost);
  document.body.append(fixture.nativeElement as HTMLElement);
  await settle(fixture);
  const host = fixture.componentInstance;
  await waitFor(fixture, () => host.designer().state.validation() !== null);
  await settle(fixture);
  const editor = engineOf(
    (host.designer() as unknown as { root(): { context: { editor(): DocxEditorInstance } } })
      .root()
      .context.editor()
  );
  return { fixture, host, editor };
}

function pane(): HTMLElement {
  return document.querySelector<HTMLElement>('[data-testid=docx-report-problems-pane]')!;
}

function problemButtons(code?: string): HTMLButtonElement[] {
  const selector = code
    ? `.docx-report-problems__button[data-code="${code}"]`
    : '.docx-report-problems__button';
  return [...pane().querySelectorAll<HTMLButtonElement>(selector)];
}

function firstBodyField(host: ProblemsHost): TemplateOutlineEntry {
  const found = host
    .designer()
    .state.markers()
    .find((entry) => entry.kind === 'field' && entry.story === 'body');
  if (!found) throw new Error('no body field');
  return found;
}

/** Give the first body field a path that does not parse, and wait for the problem. */
async function breakPath(
  fixture: ComponentFixture<ProblemsHost>,
  host: ProblemsHost
): Promise<TemplateOutlineEntry> {
  const field = firstBodyField(host);
  const result = host.designer().state.retagMarker(field, { path: 'total+tax' });
  expect(result.ok).toBe(true);
  await waitFor(fixture, () => problemButtons('invalid-path').length === 1);
  return field;
}

function countFocus(editor: DocxEditorInstance): () => number {
  let calls = 0;
  const focus = editor.focus.bind(editor);
  editor.focus = (scope) => {
    calls += 1;
    return focus(scope);
  };
  return () => calls;
}

function key(target: HTMLElement, name: string): void {
  target.dispatchEvent(new KeyboardEvent('keydown', { key: name, bubbles: true }));
}

describe('docx-report-designer problems pane', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('a valid template shows no problem and no error count', async () => {
    await mount();
    expect(pane().querySelector('h2')!.textContent).toContain('Problems');
    expect(pane().querySelector('[data-testid=docx-report-problems-count]')).toBeNull();
    expect(pane().textContent).toContain('No problems.');
    expect(problemButtons()).toHaveLength(0);
  });

  test('lists a problem with its severity, translated message, path, and the error count', async () => {
    const { fixture, host } = await mount();
    await breakPath(fixture, host);
    const [button] = problemButtons('invalid-path');
    expect(button!.dataset['severity']).toBe('error');
    expect(button!.querySelector('.docx-report-problems__severity')!.textContent).toBe('Error');
    expect(button!.querySelector('.docx-report-problems__message')!.textContent).toBe(
      'The data path "total+tax" is not valid.'
    );
    expect(button!.querySelector('.docx-report-problems__path')!.textContent).toBe('total+tax');
    expect(pane().querySelector('[data-testid=docx-report-problems-count]')!.textContent).toBe(
      '1 error'
    );
  });

  test('activating an invalid-path problem selects its control (spec "Move to a problem")', async () => {
    const { fixture, host, editor } = await mount();
    const field = await breakPath(fixture, host);
    const focusCalls = countFocus(editor);
    problemButtons('invalid-path')[0]!.click();
    await settle(fixture);
    expect(editor.surface!.state().selection).toEqual(field.selection);
    expect(focusCalls()).toBe(1);
  });

  test('the problem goes after the path is fixed', async () => {
    const { fixture, host } = await mount();
    const field = await breakPath(fixture, host);
    const broken = host
      .designer()
      .state.markers()
      .find((entry) => entry.nodeId === field.nodeId)!;
    expect(host.designer().state.retagMarker(broken, { path: 'total' }).ok).toBe(true);
    await waitFor(fixture, () => problemButtons('invalid-path').length === 0);
    expect(pane().querySelector('[data-testid=docx-report-problems-count]')).toBeNull();
  });

  test('a schema problem with no position shows as a warning and moves nowhere', async () => {
    const { fixture, host, editor } = await mount();
    host.schema.set({ version: 1, fields: { notUsed: { type: 'text' } } });
    await waitFor(fixture, () => problemButtons('unused-field').length === 1);
    const [button] = problemButtons('unused-field');
    expect(button!.dataset['severity']).toBe('warning');
    expect(button!.querySelector('.docx-report-problems__severity')!.textContent).toBe('Warning');
    expect(button!.textContent).toContain('The template does not use the schema field "notUsed".');
    expect(button!.getAttribute('aria-disabled')).toBe('true');
    const before = editor.surface!.state().selection;
    const focusCalls = countFocus(editor);
    button!.click();
    await settle(fixture);
    expect(editor.surface!.state().selection).toEqual(before);
    expect(focusCalls()).toBe(0);
  });

  test('one tab stop that the arrow keys, Home, and End move', async () => {
    const { fixture, host } = await mount();
    host.schema.set({ version: 1, fields: { a: { type: 'text' }, b: { type: 'text' } } });
    await waitFor(fixture, () => problemButtons('unused-field').length === 2);
    const buttons = problemButtons();
    expect(buttons.filter((button) => button.tabIndex === 0)).toHaveLength(1);
    expect(buttons[0]!.tabIndex).toBe(0);
    buttons[0]!.focus();
    key(buttons[0]!, 'End');
    await settle(fixture);
    const last = problemButtons().at(-1)!;
    expect(document.activeElement).toBe(last);
    expect(last.tabIndex).toBe(0);
    key(last, 'Home');
    await settle(fixture);
    expect(document.activeElement).toBe(problemButtons()[0]);
    key(problemButtons()[0]!, 'ArrowDown');
    await settle(fixture);
    expect(document.activeElement).toBe(problemButtons()[1]);
  });
});
