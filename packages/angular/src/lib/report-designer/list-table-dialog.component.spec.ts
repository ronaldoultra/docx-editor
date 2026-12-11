// The **Insert list table** dialog of `<docx-report-designer>` (`angular-report-designer`:
// "Insert list table dialog", and the list drop of `report-designer-field-drag`).
import { ChangeDetectionStrategy, Component, signal, viewChild } from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import { By } from '@angular/platform-browser';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { docx } from '../../testing/docx';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import { DocxReportFieldsPaneComponent } from './fields-pane.component';
import { DocxReportDesignerComponent } from './report-designer.component';

const PLAIN = docx('<w:p><w:r><w:t>Report for </w:t></w:r></w:p>');
const SCHEMA = {
  version: 1,
  fields: {
    company: { type: 'text' },
    'items[].name': { type: 'text' },
    'items[].qty': { type: 'number', decimals: 0 },
  },
};

@Component({
  selector: 'spec-report-list-table-host',
  imports: [DocxReportDesignerComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-report-designer [template]="template()" [schema]="schema()" />`,
})
class ListTableHost {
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

async function mount(setup: (host: ListTableHost) => void = () => {}): Promise<{
  fixture: ComponentFixture<ListTableHost>;
  host: ListTableHost;
  editor: DocxEditorInstance;
}> {
  const fixture = TestBed.createComponent(ListTableHost);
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

function byTestId<T extends HTMLElement = HTMLElement>(id: string): T {
  const found = document.querySelector<T>(`[data-testid=${id}]`);
  if (!found) throw new Error(`no ${id}`);
  return found;
}

function columnRow(key: string): HTMLElement {
  const row = document.querySelector<HTMLElement>(`.docx-report-dialog__column[data-key="${key}"]`);
  if (!row) throw new Error(`no column ${key}`);
  return row;
}

function caretAt(editor: DocxEditorInstance, offset: number, end = offset): void {
  const surface = editor.surface!;
  const paragraphId = surface.session.paragraphIds()[0]!;
  surface.setSelection({
    anchor: { paragraphId, offset },
    head: { paragraphId, offset: end },
  });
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

/** Click the button that opens the dialog, and wait for the dialog. */
async function openDialog(fixture: ComponentFixture<ListTableHost>): Promise<void> {
  const button = byTestId<HTMLButtonElement>('docx-report-insert-list-table');
  await waitFor(fixture, () => !button.disabled);
  button.click();
  await settle(fixture);
  expect(document.querySelector('[data-testid=docx-report-list-table-dialog]')).not.toBeNull();
}

function check(key: string, testId = 'docx-report-list-table-check'): void {
  columnRow(key).querySelector<HTMLInputElement>(`[data-testid=${testId}]`)!.click();
}

describe('docx-report-designer insert list table dialog', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('insert from the dialog: the table sits at the caret and the focus goes back', async () => {
    const { fixture, host, editor } = await mount();
    caretAt(editor, 'Report'.length);
    await settle(fixture);
    await openDialog(fixture);

    const list = byTestId<HTMLSelectElement>('docx-report-list-table-list');
    expect([...list.options].map((option) => option.value)).toEqual(['items']);
    expect(
      [...document.querySelectorAll('.docx-report-dialog__column')].map(
        (row) => (row as HTMLElement).dataset['key']
      )
    ).toEqual(['items[].name', 'items[].qty']);
    check('items[].name');
    check('items[].qty');
    await settle(fixture);
    const label = columnRow('items[].name').querySelector<HTMLInputElement>(
      '[data-testid=docx-report-list-table-label]'
    )!;
    expect(label.value).toBe('name');
    label.value = 'Product';
    label.dispatchEvent(new Event('input'));
    await settle(fixture);

    const focusCalls = countFocus(editor);
    byTestId('docx-report-list-table-insert').click();
    await settle(fixture);

    expect(document.querySelector('[data-testid=docx-report-list-table-dialog]')).toBeNull();
    expect(
      host
        .designer()
        .state.markers()
        .map((marker) => [marker.kind, marker.path, marker.level])
    ).toEqual([
      ['list', 'items', 'row'],
      ['field', 'name', 'inline'],
      ['field', 'qty', 'inline'],
    ]);
    expect(editor.surface!.session.bodyText()).toContain('Product');
    expect(focusCalls()).toBe(1);
  });

  test('a totals row gets a sum for each checked numeric column', async () => {
    const { fixture, host, editor } = await mount();
    caretAt(editor, 'Report'.length);
    await settle(fixture);
    await openDialog(fixture);
    check('items[].name');
    check('items[].qty');
    byTestId<HTMLInputElement>('docx-report-list-table-totals').click();
    await settle(fixture);
    // Only the numeric column offers a sum.
    expect(
      columnRow('items[].name').querySelector('[data-testid=docx-report-list-table-sum]')
    ).toBeNull();
    check('items[].qty', 'docx-report-list-table-sum');
    await settle(fixture);
    byTestId('docx-report-list-table-insert').click();
    await settle(fixture);
    const tags = host
      .designer()
      .state.markers()
      .map((marker) => marker.tag);
    expect(tags).toContain('dx:sum:items.qty');
  });

  test('a refusal shows its reason and keeps the dialog open', async () => {
    const { fixture, host, editor } = await mount();
    caretAt(editor, 2);
    await settle(fixture);
    await openDialog(fixture);
    check('items[].name');
    // The selection becomes a range while the dialog is open.
    caretAt(editor, 0, 6);
    await settle(fixture);
    byTestId('docx-report-list-table-insert').click();
    await settle(fixture);

    expect(document.querySelector('[data-testid=docx-report-list-table-dialog]')).not.toBeNull();
    expect(
      document.querySelector('[data-testid=docx-report-list-table-dialog] [role=alert]')!
        .textContent
    ).toContain('A list table goes at the cursor');
    expect(host.designer().state.markers()).toEqual([]);
  });

  test('no checked column: the dialog says so and inserts nothing', async () => {
    const { fixture, host, editor } = await mount();
    caretAt(editor, 2);
    await settle(fixture);
    await openDialog(fixture);
    byTestId('docx-report-list-table-insert').click();
    await settle(fixture);
    expect(
      document.querySelector('[data-testid=docx-report-list-table-dialog] [role=alert]')!
        .textContent
    ).toContain('Choose at least one column');
    expect(host.designer().state.markers()).toEqual([]);
  });

  test('a range selection disables the button with the reason', async () => {
    const { fixture, editor } = await mount();
    caretAt(editor, 0, 6);
    await settle(fixture);
    const button = byTestId<HTMLButtonElement>('docx-report-insert-list-table');
    await waitFor(fixture, () => button.disabled);
    expect(byTestId('docx-report-insert-list-table-reason').textContent).toContain(
      'A list table goes at the cursor'
    );
  });

  test('keyboard use: the focus starts on the list, moves stay on their button, Escape closes', async () => {
    const { fixture, host, editor } = await mount();
    caretAt(editor, 2);
    await settle(fixture);
    await openDialog(fixture);
    await settle(fixture);
    expect(document.activeElement).toBe(byTestId('docx-report-list-table-list'));

    // Every control of the dialog is a native control in the tab order.
    const controls = [
      ...document.querySelectorAll<HTMLElement>(
        '[data-testid=docx-report-list-table-dialog] select, [data-testid=docx-report-list-table-dialog] input, [data-testid=docx-report-list-table-dialog] button'
      ),
    ];
    expect(controls.every((control) => control.tabIndex >= 0)).toBe(true);

    const down = columnRow('items[].name').querySelector<HTMLButtonElement>(
      '[data-testid=docx-report-list-table-down]'
    )!;
    down.focus();
    down.click();
    await settle(fixture);
    expect(
      [...document.querySelectorAll<HTMLElement>('.docx-report-dialog__column')].map(
        (row) => row.dataset['key']
      )
    ).toEqual(['items[].qty', 'items[].name']);
    // The moved column is last, so its down button is disabled and the focus stays in its row.
    expect(columnRow('items[].name').contains(document.activeElement)).toBe(true);

    const focusCalls = countFocus(editor);
    document.activeElement!.dispatchEvent(
      new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true })
    );
    await settle(fixture);
    expect(document.querySelector('[data-testid=docx-report-list-table-dialog]')).toBeNull();
    expect(host.designer().state.markers()).toEqual([]);
    expect(focusCalls()).toBe(1);
  });

  describe('list drop from the Fields pane (task 2.5)', () => {
    const TWO_LISTS = {
      version: 1,
      fields: {
        'items[].name': { type: 'text' },
        'orders[].number': { type: 'text' },
        'orders[].total': { type: 'number', decimals: 2 },
      },
    };
    type Position = { part: string; paragraphId: string; offset: number };

    /** Drop the pane row `key` where `positionAtPoint` gives `position`, as the CDK does. */
    function dropList(
      fixture: ComponentFixture<ListTableHost>,
      editor: DocxEditorInstance,
      key: string,
      position: Position | null
    ): void {
      editor.positionAtPoint = () => position;
      const pane = fixture.debugElement.query(By.directive(DocxReportFieldsPaneComponent))
        .componentInstance as {
        rows(): readonly { key: string }[];
        onDragEnded(event: { dropPoint: { x: number; y: number } }, row: unknown): void;
      };
      const row = pane.rows().find((candidate) => candidate.key === key);
      if (!row) throw new Error(`no row ${key}`);
      pane.onDragEnded({ dropPoint: { x: 50, y: 70 } }, row);
    }

    const columnKeys = (): (string | undefined)[] =>
      [...document.querySelectorAll<HTMLElement>('.docx-report-dialog__column')].map(
        (row) => row.dataset['key']
      );

    async function twoLists() {
      const view = await mount((h) => h.schema.set(TWO_LISTS));
      caretAt(view.editor, 0);
      await settle(view.fixture);
      const paragraphId = view.editor.surface!.session.paragraphIds()[0]!;
      const at = { part: '/word/document.xml', paragraphId, offset: 'Report'.length };
      return { ...view, paragraphId, at };
    }

    test('a list drop moves the caret and opens the dialog with that list chosen', async () => {
      const { fixture, host, editor, paragraphId, at } = await twoLists();
      dropList(fixture, editor, 'orders', at);
      await settle(fixture);

      expect(document.querySelector('[data-testid=docx-report-list-table-dialog]')).not.toBeNull();
      const list = byTestId<HTMLSelectElement>('docx-report-list-table-list');
      expect([...list.options].map((option) => option.value)).toEqual(['items', 'orders']);
      expect(list.value).toBe('orders');
      expect(columnKeys()).toEqual(['orders[].number', 'orders[].total']);
      expect(editor.surface!.state().selection).toMatchObject({
        anchor: { paragraphId, offset: 'Report'.length },
        head: { paragraphId, offset: 'Report'.length },
      });

      check('orders[].number');
      await settle(fixture);
      byTestId('docx-report-list-table-insert').click();
      await settle(fixture);
      expect(
        host
          .designer()
          .state.markers()
          .map((marker) => [marker.kind, marker.path])
      ).toEqual([
        ['list', 'orders'],
        ['field', 'number'],
      ]);
    });

    test('after the dialog closes, the button opens it with the first list again', async () => {
      const { fixture, host, editor, at } = await twoLists();
      dropList(fixture, editor, 'orders', at);
      await settle(fixture);
      byTestId('docx-report-list-table-cancel').click();
      await settle(fixture);
      expect(host.designer().state.listTableInitialList()).toBeNull();

      await openDialog(fixture);
      expect(byTestId<HTMLSelectElement>('docx-report-list-table-list').value).toBe('items');
      expect(columnKeys()).toEqual(['items[].name']);
    });

    test('a refused list drop opens nothing and keeps the caret', async () => {
      const { fixture, host, editor, at } = await twoLists();
      const before = editor.surface!.state().selection;
      dropList(fixture, editor, 'orders', { ...at, paragraphId: 'no-such-paragraph' });
      await settle(fixture);

      expect(document.querySelector('[data-testid=docx-report-list-table-dialog]')).toBeNull();
      expect(host.designer().state.listTableInitialList()).toBeNull();
      expect(editor.surface!.state().selection).toEqual(before);
      expect(
        document.querySelector('[data-testid=docx-report-fields-pane] [role=status]')!.textContent
      ).toContain('Drop the field on the page.');
    });
  });
});
