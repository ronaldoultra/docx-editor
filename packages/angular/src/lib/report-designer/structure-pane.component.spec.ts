// The **Structure** pane of `<docx-report-designer>` (`angular-report-designer`: "Structure pane").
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
  selector: 'spec-report-structure-pane-host',
  imports: [DocxReportDesignerComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-report-designer [template]="template()" />`,
})
class StructureHost {
  readonly template = signal<Uint8Array | undefined>(SALES);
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

async function mount(): Promise<{
  fixture: ComponentFixture<StructureHost>;
  host: StructureHost;
  editor: DocxEditorInstance;
}> {
  const fixture = TestBed.createComponent(StructureHost);
  document.body.append(fixture.nativeElement as HTMLElement);
  await settle(fixture);
  const host = fixture.componentInstance;
  await waitFor(fixture, () => host.designer().state.markers().length > 0);
  await settle(fixture);
  const editor = engineOf(
    (host.designer() as unknown as { root(): { context: { editor(): DocxEditorInstance } } })
      .root()
      .context.editor()
  );
  return { fixture, host, editor };
}

function pane(): HTMLElement {
  return document.querySelector<HTMLElement>('[data-testid=docx-report-structure-pane]')!;
}

function rowOf(kind: string, path: string): HTMLElement | null {
  return pane().querySelector<HTMLElement>(
    `[role=treeitem][data-kind="${kind}"][data-path="${path}"]`
  );
}

function row(kind: string, path: string): HTMLElement {
  const item = rowOf(kind, path);
  if (!item) throw new Error(`no row ${kind} ${path}`);
  return item;
}

function marker(host: StructureHost, kind: string, path: string): TemplateOutlineEntry {
  const found = host
    .designer()
    .state.markers()
    .find((entry) => entry.kind === kind && entry.path === path);
  if (!found) throw new Error(`no marker ${kind} ${path}`);
  return found;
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

describe('docx-report-designer structure pane', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('shows the marker outline as a nested tree', async () => {
    await mount();
    expect(pane().querySelector('[role=tree]')).not.toBeNull();
    expect(row('list', 'dias').getAttribute('aria-level')).toBe('1');
    expect(row('list', 'vendas').getAttribute('aria-level')).toBe('2');
    expect(row('list', 'produtos').getAttribute('aria-level')).toBe('3');
    expect(row('field', 'CODIGO').getAttribute('aria-level')).toBe('4');
    expect(row('list', 'dias').getAttribute('aria-expanded')).toBe('true');
    expect(row('field', 'company').getAttribute('aria-level')).toBe('1');
    expect(row('list', 'dias').textContent).toContain('List');
    // One tab stop: the first row.
    const items = [...pane().querySelectorAll<HTMLElement>('[role=treeitem]')];
    expect(items.filter((item) => item.tabIndex === 0)).toHaveLength(1);
    expect(items[0]!.tabIndex).toBe(0);
  });

  test('activating an entry selects the marker in the document', async () => {
    const { fixture, host, editor } = await mount();
    const focusCalls = countFocus(editor);
    const entry = marker(host, 'field', 'CODIGO');
    row('field', 'CODIGO').click();
    await settle(fixture);
    expect(editor.surface!.state().selection).toEqual(entry.selection);
    expect(focusCalls()).toBe(1);
    expect(host.designer().state.scope()).toBe('dias[].vendas[].produtos[]');
  });

  test('the twisty collapses and expands an entry and selects nothing', async () => {
    const { fixture, editor } = await mount();
    const before = editor.surface!.state().selection;
    const twisty = (): HTMLElement =>
      row('list', 'dias').querySelector<HTMLElement>('[data-testid=docx-report-twisty]')!;
    twisty().click();
    await settle(fixture);
    expect(row('list', 'dias').getAttribute('aria-expanded')).toBe('false');
    expect(rowOf('list', 'vendas')).toBeNull();
    twisty().click();
    await settle(fixture);
    expect(row('list', 'dias').getAttribute('aria-expanded')).toBe('true');
    expect(row('list', 'vendas').getAttribute('aria-level')).toBe('2');
    expect(editor.surface!.state().selection).toEqual(before);
  });

  test('collapses and expands an entry with the arrow keys', async () => {
    const { fixture } = await mount();
    const dias = row('list', 'dias');
    dias.focus();
    key(dias, 'ArrowLeft');
    await settle(fixture);
    expect(row('list', 'dias').getAttribute('aria-expanded')).toBe('false');
    expect(rowOf('list', 'vendas')).toBeNull();
    key(row('list', 'dias'), 'ArrowRight');
    await settle(fixture);
    expect(rowOf('list', 'vendas')).not.toBeNull();
    key(row('list', 'dias'), 'ArrowRight');
    await settle(fixture);
    // Right on an expanded entry moves to its first child.
    expect(document.activeElement).toBe(row('field', 'DTACOMP'));
  });

  test('renames an entry in place', async () => {
    const { fixture, host } = await mount();
    row('field', 'CODIGO').querySelector<HTMLElement>('[data-testid=docx-report-rename]')!.click();
    await settle(fixture);
    const field = pane().querySelector<HTMLInputElement>('[data-testid=docx-report-rename-input]')!;
    expect(document.activeElement).toBe(field);
    expect(field.value).toBe('CODIGO');
    field.value = 'SKU';
    key(field, 'Enter');
    await settle(fixture);
    expect(pane().querySelector('[data-testid=docx-report-rename-input]')).toBeNull();
    expect(rowOf('field', 'CODIGO')).toBeNull();
    expect(marker(host, 'field', 'SKU').scope).toBe('dias[].vendas[].produtos[]');
    expect(document.activeElement).toBe(row('field', 'SKU'));
  });

  test('a refused rename shows the reason and keeps the path', async () => {
    const { fixture } = await mount();
    const produtos = row('list', 'produtos');
    produtos.focus();
    key(produtos, 'F2');
    await settle(fixture);
    const field = pane().querySelector<HTMLInputElement>('[data-testid=docx-report-rename-input]')!;
    field.value = '  ';
    key(field, 'Enter');
    await settle(fixture);
    expect(pane().querySelector('[role=status]')!.textContent).toContain(
      'The data path is not valid.'
    );
    key(field, 'Escape');
    await settle(fixture);
    expect(pane().querySelector('[data-testid=docx-report-rename-input]')).toBeNull();
    expect(rowOf('list', 'produtos')).not.toBeNull();
  });

  test('Remove from the pane: the marker goes, its rows stay', async () => {
    const { fixture, host, editor } = await mount();
    const text = editor.surface!.session.bodyText();
    row('list', 'produtos').querySelector<HTMLElement>('[data-testid=docx-report-remove]')!.click();
    await settle(fixture);
    expect(rowOf('list', 'produtos')).toBeNull();
    expect(
      host
        .designer()
        .state.markers()
        .some((entry) => entry.path === 'produtos')
    ).toBe(false);
    expect(editor.surface!.session.bodyText()).toBe(text);
    // The fields of the removed list stay, one level up.
    expect(row('field', 'CODIGO').getAttribute('aria-level')).toBe('3');
  });

  test('Delete removes the entry with the tab stop', async () => {
    const { fixture } = await mount();
    const vendas = row('list', 'vendas');
    vendas.focus();
    key(vendas, 'Delete');
    await settle(fixture);
    expect(rowOf('list', 'vendas')).toBeNull();
    expect(row('list', 'produtos').getAttribute('aria-level')).toBe('2');
  });

  test('an empty document shows the empty message', async () => {
    const fixture = TestBed.createComponent(StructureHost);
    fixture.componentInstance.template.set(undefined);
    document.body.append(fixture.nativeElement as HTMLElement);
    await waitFor(fixture, () => fixture.componentInstance.designer().state.designer() !== null);
    await settle(fixture);
    expect(pane().textContent).toContain('The template has no markers.');
  });
});
