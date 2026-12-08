// The **Fields** pane of `<docx-report-designer>` (`angular-report-designer`: "Fields pane",
// and "Drag a field from the Fields pane" of `report-designer-field-drag`).
import { ChangeDetectionStrategy, Component, signal, viewChild } from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { strFromU8, unzipSync } from 'fflate';
import { docx, headerDocx } from '../../testing/docx';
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

const PLAIN = docx('<w:p><w:r><w:t>Report for </w:t></w:r></w:p>');
const SCHEMA = {
  version: 1,
  fields: {
    company: { type: 'text' },
    'items[].name': { type: 'text' },
  },
};

@Component({
  selector: 'spec-report-fields-pane-host',
  imports: [DocxReportDesignerComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-report-designer [template]="template()" [schema]="schema()" />`,
})
class FieldsHost {
  readonly template = signal<Uint8Array>(PLAIN);
  readonly schema = signal<unknown>(SCHEMA);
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

async function mount(setup: (host: FieldsHost) => void = () => {}): Promise<{
  fixture: ComponentFixture<FieldsHost>;
  host: FieldsHost;
  editor: DocxEditorInstance;
}> {
  const fixture = TestBed.createComponent(FieldsHost);
  setup(fixture.componentInstance);
  document.body.append(fixture.nativeElement as HTMLElement);
  await settle(fixture);
  const host = fixture.componentInstance;
  await waitFor(
    fixture,
    () => host.designer().state.designer() !== null && host.designer().state.catalog() !== null
  );
  await settle(fixture);
  const editor = engineOf(
    (host.designer() as unknown as { editorRef(): { getEditor(): DocxEditorInstance } })
      .editorRef()
      .getEditor()
  );
  return { fixture, host, editor };
}

function row(key: string): HTMLElement {
  const item = document.querySelector<HTMLElement>(`[role=treeitem][data-key="${key}"]`);
  if (!item) throw new Error(`no row ${key}`);
  return item;
}

function caretInText(editor: DocxEditorInstance): void {
  const surface = editor.surface!;
  const paragraphId = surface.session.paragraphIds()[0]!;
  const offset = 'Report'.length;
  surface.setSelection({ anchor: { paragraphId, offset }, head: { paragraphId, offset } });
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

describe('docx-report-designer fields pane', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('shows the catalog as a tree', async () => {
    await mount();
    const tree = document.querySelector('[data-testid=docx-report-fields-pane] [role=tree]')!;
    expect(tree).not.toBeNull();
    const items = [...tree.querySelectorAll<HTMLElement>('[role=treeitem]')];
    expect(items.map((item) => [item.dataset['key'], item.getAttribute('aria-level')])).toEqual([
      ['company', '1'],
      ['items', '1'],
      ['items[].name', '2'],
      ['items#count', '2'],
      ['@system', '1'],
      ['@system#page', '2'],
      ['@system#numPages', '2'],
      ['@system#now', '2'],
    ]);
    expect(row('items').getAttribute('aria-expanded')).toBe('true');
    // One tab stop: the first row.
    expect(items.map((item) => item.tabIndex)).toEqual([0, -1, -1, -1, -1, -1, -1, -1]);
  });

  test('activating a field in the root scope inserts it at the caret and focuses the document', async () => {
    const { fixture, host, editor } = await mount();
    caretInText(editor);
    await settle(fixture);
    const focusCalls = countFocus(editor);

    row('company').click();
    await settle(fixture);

    const markers = host.designer().state.markers();
    expect(markers.map((marker) => [marker.kind, marker.path, marker.tag])).toEqual([
      ['field', 'company', 'dx:field:company'],
    ]);
    expect(focusCalls()).toBe(1);
  });

  test('a field outside the scope at the caret shows as unavailable with the reason', async () => {
    const { fixture, host, editor } = await mount((h) => {
      h.template.set(SALES);
      h.schema.set(SALES_SCHEMA);
    });
    const state = host.designer().state;
    await waitFor(fixture, () => state.markers().some((marker) => marker.path === 'vendas'));
    const vendas = state.markers().find((marker) => marker.path === 'vendas')!;
    const anchor = vendas.selection!.anchor;
    editor.surface!.setSelection({ anchor, head: anchor });
    await waitFor(fixture, () => state.scope() === 'dias[].vendas[]');
    await settle(fixture);

    const dtacomp = row('dias[].DTACOMP');
    expect(dtacomp.getAttribute('aria-disabled')).toBe('true');
    expect(dtacomp.textContent).toContain('Not available here');
    expect(row('dias[].vendas[].TOTAL').getAttribute('aria-disabled')).toBeNull();
    // A root field stays available inside a list.
    expect(row('company').getAttribute('aria-disabled')).toBeNull();

    // Activating it changes nothing and says why.
    const before = state.markers().length;
    dtacomp.click();
    await settle(fixture);
    expect(state.markers()).toHaveLength(before);
    expect(
      document.querySelector('[data-testid=docx-report-fields-pane] [role=status]')!.textContent
    ).toContain('Not available here');
  });

  test('a list entry offers wrap as list', async () => {
    const { fixture, host, editor } = await mount((h) =>
      h.template.set(
        docx('<w:p><w:r><w:t>One</w:t></w:r></w:p><w:p><w:r><w:t>Two</w:t></w:r></w:p>')
      )
    );
    expect(row('company').querySelector('[data-testid=docx-report-wrap-list]')).toBeNull();
    const button = row('items').querySelector<HTMLElement>('[data-testid=docx-report-wrap-list]')!;
    expect(button.textContent?.trim()).toBe('Wrap as list');

    const [first, second] = editor.surface!.session.paragraphIds();
    editor.surface!.setSelection({
      anchor: { paragraphId: first!, offset: 0 },
      head: { paragraphId: second!, offset: 3 },
    });
    await settle(fixture);
    button.click();
    await settle(fixture);

    expect(
      host
        .designer()
        .state.markers()
        .map((marker) => [marker.kind, marker.path, marker.level])
    ).toEqual([['list', 'items', 'block']]);
  });

  describe('drag (task 2.2)', () => {
    const draggable = (key: string): boolean => !row(key).classList.contains('cdk-drag-disabled');

    test('available value and list entries drag; other rows do not', async () => {
      await mount();
      expect(row('company').classList.contains('cdk-drag')).toBe(true);
      expect(draggable('company')).toBe(true);
      expect(draggable('items')).toBe(true);
      // Unavailable at the root scope: a field of the `items` list.
      expect(row('items[].name').getAttribute('aria-disabled')).toBe('true');
      expect(draggable('items[].name')).toBe(false);
      // Aggregate and system rows insert at the caret only.
      expect(draggable('items#count')).toBe(false);
      expect(draggable('@system')).toBe(false);
      expect(draggable('@system#now')).toBe(false);
    });

    test('an entry that becomes unavailable stops dragging', async () => {
      const { fixture, host, editor } = await mount((h) => {
        h.template.set(SALES);
        h.schema.set(SALES_SCHEMA);
      });
      const state = host.designer().state;
      expect(draggable('dias[].DTACOMP')).toBe(false);
      await waitFor(fixture, () => state.markers().some((marker) => marker.path === 'vendas'));
      const anchor = state.markers().find((marker) => marker.path === 'vendas')!.selection!.anchor;
      editor.surface!.setSelection({ anchor, head: anchor });
      await waitFor(fixture, () => state.scope() === 'dias[].vendas[]');
      await settle(fixture);
      expect(draggable('dias[].DTACOMP')).toBe(false);
      expect(draggable('dias[].vendas[].TOTAL')).toBe(true);
      expect(draggable('company')).toBe(true);
    });

    test('a read-only designer drags nothing', async () => {
      const { fixture, editor } = await mount();
      const snapshot = editor.snapshot.bind(editor);
      editor.snapshot = () => ({ ...snapshot(), editable: false });
      // Any published change makes the pane read the snapshot again.
      caretInText(editor);
      await settle(fixture);
      expect(draggable('company')).toBe(false);
      expect(draggable('items')).toBe(false);
    });

    test('a row click still inserts the field', async () => {
      const { fixture, host, editor } = await mount();
      caretInText(editor);
      await settle(fixture);
      row('company').click();
      await settle(fixture);
      expect(
        host
          .designer()
          .state.markers()
          .map((marker) => marker.path)
      ).toEqual(['company']);
    });
  });

  test('the twisty of a list entry collapses it and inserts nothing', async () => {
    const { fixture, host } = await mount();
    const items = row('items');
    expect(items.getAttribute('aria-expanded')).toBe('true');
    items.querySelector<HTMLElement>('[data-testid=docx-report-twisty]')!.click();
    await settle(fixture);
    expect(row('items').getAttribute('aria-expanded')).toBe('false');
    expect(host.designer().state.markers()).toHaveLength(0);
    row('items').querySelector<HTMLElement>('[data-testid=docx-report-twisty]')!.click();
    await settle(fixture);
    expect(row('items').getAttribute('aria-expanded')).toBe('true');
    expect(host.designer().state.markers()).toHaveLength(0);
  });

  test('the tree is operable with the keyboard', async () => {
    const { fixture, host, editor } = await mount();
    caretInText(editor);
    await settle(fixture);
    const tree = document.querySelector<HTMLElement>('[role=tree]')!;
    const key = (name: string): void => {
      document.activeElement!.dispatchEvent(
        new KeyboardEvent('keydown', { key: name, bubbles: true, cancelable: true })
      );
    };

    row('company').focus();
    key('ArrowDown');
    await settle(fixture);
    expect((document.activeElement as HTMLElement).dataset['key']).toBe('items');
    key('ArrowLeft');
    await settle(fixture);
    expect(row('items').getAttribute('aria-expanded')).toBe('false');
    expect(tree.querySelector('[data-key="items[].name"]')).toBeNull();
    key('ArrowRight');
    await settle(fixture);
    key('ArrowRight');
    await settle(fixture);
    expect((document.activeElement as HTMLElement).dataset['key']).toBe('items[].name');
    key('ArrowLeft');
    await settle(fixture);
    expect((document.activeElement as HTMLElement).dataset['key']).toBe('items');
    key('Home');
    await settle(fixture);
    expect((document.activeElement as HTMLElement).dataset['key']).toBe('company');

    key('Enter');
    await settle(fixture);
    expect(
      host
        .designer()
        .state.markers()
        .map((marker) => marker.tag)
    ).toEqual(['dx:field:company']);
  });

  describe('aggregates', () => {
    const NUMBERS = {
      version: 1,
      fields: {
        company: { type: 'text' },
        'items[].name': { type: 'text' },
        'items[].price': { type: 'currency', currency: 'BRL' },
      },
    };

    const tags = (host: FieldsHost) =>
      host
        .designer()
        .state.markers()
        .map((marker) => marker.tag);

    test('count of sales (spec scenario "Count of sales")', async () => {
      const { fixture, host, editor } = await mount((h) => h.schema.set(NUMBERS));
      caretInText(editor);
      await settle(fixture);
      const count = row('items#count');
      expect(count.textContent).toContain('Count');
      expect(count.getAttribute('aria-label')).toBe('Count of items');
      count.click();
      await settle(fixture);
      expect(tags(host)).toEqual(['dx:count:items']);
    });

    test('a number below a list opens to sum, average, minimum, and maximum', async () => {
      const { fixture, host, editor } = await mount((h) => h.schema.set(NUMBERS));
      caretInText(editor);
      await settle(fixture);
      const price = row('items[].price');
      // Closed at first, so the totals do not crowd the tree.
      expect(price.getAttribute('aria-expanded')).toBe('false');
      expect(document.querySelector('[data-key="items[].price#sum"]')).toBeNull();
      price.querySelector<HTMLElement>('[data-testid=docx-report-twisty]')!.click();
      await settle(fixture);
      expect(
        [...document.querySelectorAll<HTMLElement>('[role=treeitem]')].map(
          (item) => item.dataset['key']
        )
      ).toEqual([
        'company',
        'items',
        'items[].name',
        'items[].price',
        'items[].price#sum',
        'items[].price#avg',
        'items[].price#min',
        'items[].price#max',
        'items#count',
        '@system',
        '@system#page',
        '@system#numPages',
        '@system#now',
      ]);
      expect(row('items[].price#avg').getAttribute('aria-label')).toBe('Average of price');
      row('items[].price#sum').click();
      await settle(fixture);
      expect(tags(host)).toEqual(['dx:sum:items.price']);
    });

    test('the aggregate rows are operable with the keyboard', async () => {
      const { fixture, host, editor } = await mount((h) => h.schema.set(NUMBERS));
      caretInText(editor);
      await settle(fixture);
      const key = (name: string): void => {
        document.activeElement!.dispatchEvent(
          new KeyboardEvent('keydown', { key: name, bubbles: true, cancelable: true })
        );
      };
      row('items[].price').focus();
      key('ArrowRight');
      await settle(fixture);
      key('ArrowRight');
      await settle(fixture);
      expect((document.activeElement as HTMLElement).dataset['key']).toBe('items[].price#sum');
      key('ArrowDown');
      await settle(fixture);
      key('Enter');
      await settle(fixture);
      expect(tags(host)).toEqual(['dx:avg:items.price']);
    });

    test("a total of a field of the caret's own list is unavailable", async () => {
      const { fixture, host, editor } = await mount((h) => {
        h.template.set(SALES);
        h.schema.set(SALES_SCHEMA);
      });
      const state = host.designer().state;
      await waitFor(fixture, () => state.markers().some((marker) => marker.path === 'vendas'));
      const vendas = state.markers().find((marker) => marker.path === 'vendas')!;
      const anchor = vendas.selection!.anchor;
      editor.surface!.setSelection({ anchor, head: anchor });
      await waitFor(fixture, () => state.scope() === 'dias[].vendas[]');
      row('dias[].vendas[].TOTAL')
        .querySelector<HTMLElement>('[data-testid=docx-report-twisty]')!
        .click();
      await settle(fixture);
      const sum = row('dias[].vendas[].TOTAL#sum');
      expect(sum.getAttribute('aria-disabled')).toBe('true');
      expect(sum.textContent).toContain('This total reads no list from here');
      expect(row('dias[].vendas#count').getAttribute('aria-disabled')).toBeNull();
    });
  });

  describe('system fields', () => {
    const status = () =>
      document.querySelector('[data-testid=docx-report-fields-pane] [role=status]')!.textContent;

    async function inHeader(): Promise<Awaited<ReturnType<typeof mount>>> {
      const mounted = await mount((h) => h.template.set(headerDocx()));
      expect(mounted.editor.exec({ type: 'editHeaderFooter', position: 'header' }).ok).toBe(true);
      await waitFor(
        mounted.fixture,
        () => row('@system#page').getAttribute('aria-disabled') === null
      );
      return mounted;
    }

    async function headerXml(editor: DocxEditorInstance): Promise<string> {
      const saved = new Uint8Array(await editor.save());
      return strFromU8(unzipSync(saved)['word/header1.xml']!);
    }

    test('the System group lists page number, total pages, and issue time', async () => {
      await mount();
      expect(row('@system').textContent).toContain('System');
      expect(row('@system').getAttribute('aria-expanded')).toBe('true');
      expect(row('@system#page').textContent).toContain('Page number');
      expect(row('@system#numPages').textContent).toContain('Total pages');
      expect(row('@system#now').textContent).toContain('Issue time');
    });

    test('page fields in the body are unavailable with the reason (spec scenario "Page number in the body")', async () => {
      const { fixture, host, editor } = await mount();
      caretInText(editor);
      await settle(fixture);
      for (const key of ['@system#page', '@system#numPages']) {
        expect(row(key).getAttribute('aria-disabled')).toBe('true');
        expect(row(key).textContent).toContain('Page fields go in a header or a footer.');
      }
      expect(row('@system#now').getAttribute('aria-disabled')).toBeNull();

      row('@system#page').click();
      await settle(fixture);
      expect(status()).toContain('Page fields go in a header or a footer.');
      expect(host.designer().state.markers()).toEqual([]);
    });

    test('issue time in the body inserts dx:sys:now and focuses the document', async () => {
      const { fixture, host, editor } = await mount();
      caretInText(editor);
      await settle(fixture);
      const focusCalls = countFocus(editor);
      row('@system#now').click();
      await settle(fixture);
      expect(
        host
          .designer()
          .state.markers()
          .map((marker) => [marker.kind, marker.tag, marker.story])
      ).toEqual([['sys', 'dx:sys:now', 'body']]);
      expect(focusCalls()).toBe(1);
      expect(status()?.trim()).toBe('');
    });

    test('issue time in the header (spec scenario "Issue time in the header")', async () => {
      const { fixture, host, editor } = await inHeader();
      row('@system#now').click();
      await settle(fixture);
      expect(
        host
          .designer()
          .state.markers()
          .map((marker) => [marker.kind, marker.tag, marker.story])
      ).toEqual([['sys', 'dx:sys:now', 'header']]);
      expect(await headerXml(editor)).toContain('w:val="dx:sys:now"');
    });

    test('page number and total pages in the header insert Word fields', async () => {
      const { fixture, editor } = await inHeader();
      row('@system#page').click();
      await settle(fixture);
      expect(status()?.trim()).toBe('');
      row('@system#numPages').click();
      await settle(fixture);
      const xml = await headerXml(editor);
      expect(xml).toContain('PAGE');
      expect(xml).toContain('NUMPAGES');
    });

    test('the System group is operable with the keyboard', async () => {
      const { fixture, host, editor } = await mount();
      caretInText(editor);
      await settle(fixture);
      const key = (name: string): void => {
        document.activeElement!.dispatchEvent(
          new KeyboardEvent('keydown', { key: name, bubbles: true, cancelable: true })
        );
      };
      row('company').focus();
      key('End');
      await settle(fixture);
      expect((document.activeElement as HTMLElement).dataset['key']).toBe('@system#now');
      key('ArrowLeft');
      await settle(fixture);
      expect((document.activeElement as HTMLElement).dataset['key']).toBe('@system');
      key('ArrowLeft');
      await settle(fixture);
      expect(row('@system').getAttribute('aria-expanded')).toBe('false');
      expect(document.querySelector('[data-key="@system#now"]')).toBeNull();
      key('ArrowRight');
      await settle(fixture);
      key('ArrowRight');
      await settle(fixture);
      key('ArrowDown');
      await settle(fixture);
      key('ArrowDown');
      await settle(fixture);
      expect((document.activeElement as HTMLElement).dataset['key']).toBe('@system#now');
      key('Enter');
      await settle(fixture);
      expect(
        host
          .designer()
          .state.markers()
          .map((marker) => marker.tag)
      ).toEqual(['dx:sys:now']);
    });
  });
});
