// `<docx-report-designer>` inputs and save (`angular-report-designer`: "Designer inputs" and
// "Save the template and the schema").
import { ChangeDetectionStrategy, Component, signal, viewChild } from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import {
  contextMenuPanel,
  contextMenuSlots,
  rightClick,
  scrollerOf,
} from '../../testing/context-menu';
import { docx } from '../../testing/docx';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import type { DocxEditorColorMode } from '../color-mode';
import { DocxEditorComponent } from '../docx-editor.component';
import {
  snapOption,
  type DocxEditorResolvedSnapOptions,
  type DocxEditorSnapInput,
} from '../snap/snap-options';
import { DocxReportDesignerComponent } from './report-designer.component';
import type { DocxReportTemplateChange } from './report-designer-state';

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
) as { version: 1; locale: string; fields: Record<string, unknown> };

const field = (tag: string, text: string): string =>
  `<w:p><w:sdt><w:sdtPr><w:tag w:val="${tag}"/><w:text/></w:sdtPr><w:sdtContent>` +
  `<w:r><w:t>${text}</w:t></w:r></w:sdtContent></w:sdt></w:p>`;

const COMPANY = docx(field('dx:field:company', 'Company'));
const TABLE = docx(
  '<w:p><w:r><w:t>Before</w:t></w:r></w:p>' +
    '<w:tbl><w:tblGrid><w:gridCol w:w="3600"/></w:tblGrid>' +
    `<w:tr><w:tc>${field('dx:field:company', 'Company')}</w:tc></w:tr></w:tbl>`
);
const LIST_TABLE = docx(
  '<w:p><w:r><w:t>Before</w:t></w:r></w:p>' +
    '<w:tbl><w:tblGrid><w:gridCol w:w="3600"/><w:gridCol w:w="3600"/></w:tblGrid>' +
    '<w:tr><w:tc><w:p><w:r><w:t>Name</w:t></w:r></w:p></w:tc>' +
    '<w:tc><w:p><w:r><w:t>Total</w:t></w:r></w:p></w:tc></w:tr>' +
    '<w:sdt><w:sdtPr><w:tag w:val="dx:list:items"/></w:sdtPr><w:sdtContent>' +
    `<w:tr><w:tc>${field('dx:field:name', 'name')}</w:tc>` +
    `<w:tc>${field('dx:field:total', 'total')}</w:tc></w:tr>` +
    '</w:sdtContent></w:sdt></w:tbl>' +
    '<w:p/>'
);
const BROKEN = docx(field('dx:field:a..b', 'Broken'));

@Component({
  selector: 'spec-report-designer-host',
  imports: [DocxReportDesignerComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-report-designer
    [template]="template()"
    [schema]="schema()"
    [sampleData]="sampleData()"
    [colorMode]="colorMode()"
    (templateChange)="changes.push($event)"
  />`,
})
class DesignerHost {
  readonly template = signal<Uint8Array | undefined>(undefined);
  readonly schema = signal<unknown>(undefined);
  readonly sampleData = signal<unknown>(undefined);
  readonly colorMode = signal<DocxEditorColorMode>('light');
  readonly changes: DocxReportTemplateChange[] = [];
  readonly designer = viewChild.required(DocxReportDesignerComponent);
}

async function mount(
  setup: (host: DesignerHost) => void = () => {}
): Promise<{ fixture: ComponentFixture<DesignerHost>; host: DesignerHost }> {
  const fixture = TestBed.createComponent(DesignerHost);
  setup(fixture.componentInstance);
  document.body.append(fixture.nativeElement as HTMLElement);
  await settle(fixture);
  // The template lane and the designer load with `import()`.
  await waitFor(fixture, () => fixture.componentInstance.designer().state.designer() !== null);
  return { fixture, host: fixture.componentInstance };
}

async function waitFor(
  fixture: ComponentFixture<unknown>,
  condition: () => boolean,
  rounds = 40
): Promise<void> {
  for (let round = 0; round < rounds && !condition(); round += 1) await settle(fixture, 1);
  expect(condition()).toBe(true);
}

function engine(host: { designer(): DocxReportDesignerComponent }): DocxEditorInstance {
  const editor = (host.designer() as unknown as { editorRef(): { getEditor(): unknown } })
    .editorRef()
    .getEditor() as DocxEditorInstance | null;
  return engineOf(editor);
}

function labels(): string[] {
  return [...document.querySelectorAll<HTMLElement>('.docx-template-marker-label')].map(
    (label) => label.textContent ?? ''
  );
}

describe('docx-report-designer', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('with no template it opens a blank document in design view', async () => {
    const { fixture, host } = await mount();
    const editor = engine(host);
    expect(editor.surface!.session.bodyText()).toBe('');
    expect(editor.surface!.layout().pages.length).toBe(1);

    // Design view: a field inserted at the caret shows its data path, and no label.
    const result = host.designer().state.designer()!.insertTemplateMarker({
      kind: 'field',
      path: 'company',
    });
    expect(result.ok).toBe(true);
    await settle(fixture);
    expect(labels()).toEqual([]);
    expect(editor.surface!.session.bodyText()).toBe('company');
    expect(
      host
        .designer()
        .state.markers()
        .map((marker) => marker.path)
    ).toEqual(['company']);
  });

  test('colorMode dark puts the design editor and its mode bar in dark mode, and a change applies at once', async () => {
    const { fixture, host } = await mount((h) => h.colorMode.set('dark'));
    const editor = () =>
      document.querySelector<HTMLElement>(
        '[data-testid="docx-report-designer"] [data-testid="docx-editor"]'
      )!;
    expect(editor().classList.contains('dark')).toBe(true);
    expect(editor().querySelector('[data-testid="docx-report-designer-modebar"]')).not.toBeNull();

    host.colorMode.set('light');
    await settle(fixture);
    expect(editor().classList.contains('dark')).toBe(false);
  });

  test('design view shows the menu bar and the toolbar, and File > Save runs save()', async () => {
    const { fixture, host } = await mount((h) => h.template.set(COMPANY));
    const chrome = document.querySelector(
      '[data-testid="docx-report-designer"] [data-testid="docx-editor-chrome-band"]'
    )!;
    const menubar = chrome.querySelector<HTMLElement>('[data-testid="docx-menubar"]');
    expect(menubar).not.toBeNull();
    const menus = [...menubar!.querySelectorAll<HTMLElement>('[role=menuitem]')].map((item) =>
      item.textContent?.trim()
    );
    expect(menus).toEqual(['File', 'Format', 'Insert', 'Review']);
    expect(chrome.querySelector('fieldset[docxEditorToolbar]')).not.toBeNull();

    (host.designer() as unknown as { menuSave: () => void }).menuSave();
    await waitFor(fixture, () => host.changes.length === 1);
    expect(host.changes[0]!.template.byteLength).toBeGreaterThan(0);
  });

  test('the Fields pane sits before the page, and the other panes after it', async () => {
    await mount((h) => h.template.set(COMPANY));
    const workspace = document.querySelector(
      '[data-testid="docx-report-designer"] [data-testid="docx-editor-workspace"]'
    )!;
    const order = [...workspace.children]
      .map((child) => child.getAttribute('data-testid') ?? child.tagName.toLowerCase())
      .filter((id) =>
        [
          'docx-report-designer-catalog',
          'docx-editor-scroll',
          'docx-report-designer-panes',
        ].includes(id)
      );
    expect(order).toEqual([
      'docx-report-designer-catalog',
      'docx-editor-scroll',
      'docx-report-designer-panes',
    ]);
    expect(
      workspace.querySelector('[data-testid="docx-report-designer-catalog"]')!.children
    ).toHaveLength(1);
    expect(
      [...workspace.querySelector('[data-testid="docx-report-designer-panes"]')!.children].map(
        (pane) => pane.tagName.toLowerCase()
      )
    ).toEqual([
      'docx-report-structure-pane',
      'docx-report-marker-inspector',
      'docx-report-problems-pane',
    ]);
  });

  test('the panes keep their widths, and the scope class does not nest', async () => {
    await mount((h) => h.template.set(COMPANY));
    const frame = document.querySelector<HTMLElement>('[data-testid="docx-report-designer"]')!;
    const width = (testId: string): string =>
      getComputedStyle(frame.querySelector<HTMLElement>(`[data-testid="${testId}"]`)!).width;
    expect(width('docx-report-designer-catalog')).toBe('260px');
    expect(width('docx-report-designer-panes')).toBe('300px');
    // Only the design editor carries the scope class. The mode bar is in its title bar, after the
    // menu bar.
    expect(frame.classList.contains('docx-editor')).toBe(false);
    expect(frame.querySelectorAll('.docx-editor .docx-editor')).toHaveLength(0);
    const modebar = frame.querySelector<HTMLElement>(
      '[data-testid="docx-report-designer-modebar"]'
    )!;
    expect(modebar.closest('.docx-ng-title-bar')).not.toBeNull();
    const menuBar = frame.querySelector('.docx-ng-menu-bar')!;
    expect(
      menuBar.compareDocumentPosition(modebar) & Node.DOCUMENT_POSITION_FOLLOWING
    ).toBeTruthy();
  });

  test('a new sample data reference updates the fields and keeps the document', async () => {
    const { fixture, host } = await mount((h) => {
      h.template.set(COMPANY);
      h.sampleData.set({ company: 'ACME' });
    });
    const editor = engine(host);
    const state = host.designer().state;
    await waitFor(fixture, () => state.catalog() !== null);
    expect([...state.catalog()!.entries.keys()]).toEqual(['company']);

    const paragraphId = editor.surface!.session.paragraphIds()[0]!;
    editor.surface!.setSelection({
      anchor: { paragraphId, offset: 0 },
      head: { paragraphId, offset: 0 },
    });
    expect(editor.exec({ type: 'insertText', text: 'Hi ' }).ok).toBe(true);
    await settle(fixture);
    const text = editor.surface!.session.bodyText();
    const selection = editor.surface!.state().selection;
    expect(editor.snapshot().canUndo).toBe(true);

    host.sampleData.set({ company: 'ACME', title: 'Sales' });
    await settle(fixture);
    expect([...state.catalog()!.entries.keys()]).toEqual(['company', 'title']);
    expect(engine(host)).toBe(editor);
    expect(editor.surface!.session.bodyText()).toBe(text);
    expect(editor.surface!.state().selection).toEqual(selection);
    expect(editor.snapshot().canUndo).toBe(true);
  });

  test('a new schema reference updates the fields and keeps the document', async () => {
    const { fixture, host } = await mount((h) => h.template.set(COMPANY));
    const editor = engine(host);
    const state = host.designer().state;
    await waitFor(fixture, () => state.catalog() !== null);
    expect(state.catalog()!.entries.size).toBe(0);
    const text = editor.surface!.session.bodyText();

    host.schema.set({ version: 1, fields: { company: { type: 'text' } } });
    await settle(fixture);
    expect([...state.catalog()!.entries.keys()]).toEqual(['company']);
    expect(engine(host)).toBe(editor);
    expect(editor.surface!.session.bodyText()).toBe(text);
  });

  test('a new template reference opens the new template and drops the undo history', async () => {
    const { fixture, host } = await mount((h) => h.template.set(COMPANY));
    const editor = engine(host);
    const paragraphId = editor.surface!.session.paragraphIds()[0]!;
    editor.surface!.setSelection({
      anchor: { paragraphId, offset: 0 },
      head: { paragraphId, offset: 0 },
    });
    expect(editor.exec({ type: 'insertText', text: 'Hi ' }).ok).toBe(true);
    await settle(fixture);
    expect(editor.snapshot().canUndo).toBe(true);

    host.template.set(SALES);
    await settle(fixture);
    const state = host.designer().state;
    await waitFor(fixture, () => state.markers().some((marker) => marker.path === 'dias'));
    expect(engine(host).snapshot().canUndo).not.toBe(true);
    // The new document shows in design view too.
    await waitFor(fixture, () => labels().includes('List dias'));
  });

  test('save after a format change returns the format, and templateChange emits the same', async () => {
    const { version, locale, fields } = SALES_SCHEMA;
    const schema = { version, locale, fields: { ...fields } };
    delete schema.fields['dias[].vendas[].TOTAL'];
    const { fixture, host } = await mount((h) => {
      h.template.set(SALES);
      h.schema.set(schema);
    });
    const state = host.designer().state;
    await waitFor(fixture, () => state.schemaRead() !== null);

    expect(
      state.setFieldFormat('dias[].vendas[].TOTAL', { type: 'currency', currency: 'BRL' })
    ).toEqual([]);
    const saved = await host.designer().save();
    await settle(fixture);

    expect(saved.schema.fields['dias[].vendas[].TOTAL']).toEqual({
      type: 'currency',
      currency: 'BRL',
    });
    expect(saved.schema.locale).toBe('pt-BR');
    // The host's own schema object is not changed.
    expect(schema.fields['dias[].vendas[].TOTAL']).toBeUndefined();
    expect(saved.template.byteLength).toBeGreaterThan(0);
    expect(host.changes).toHaveLength(1);
    expect(host.changes[0]!.template).toBe(saved.template);
    expect(host.changes[0]!.schema).toBe(saved.schema);
  });

  test('a format that the schema refuses leaves the schema unchanged', async () => {
    const { fixture, host } = await mount((h) => h.template.set(COMPANY));
    const state = host.designer().state;
    await waitFor(fixture, () => state.schemaRead() !== null);
    state.setFieldFormat('company', { type: 'date', pattern: 'dd/MM/yyyy' });
    const before = state.schema();

    const problems = state.setFieldFormat('company', { type: 'date', pattern: 'dd/QQ/yyyy' });
    expect(problems.length).toBeGreaterThan(0);
    expect(state.schema()).toBe(before);
  });

  test('save infers a type for each used path that has no format', async () => {
    const { fixture, host } = await mount((h) => {
      h.template.set(COMPANY);
      h.schema.set({ version: 1, fields: { unused: { type: 'number' } } });
      h.sampleData.set({ company: 'ACME' });
    });
    await waitFor(fixture, () => host.designer().state.markers().length === 1);
    const saved = await host.designer().save();
    expect(saved.schema.fields).toEqual({
      unused: { type: 'number' },
      company: { type: 'text' },
    });
  });

  test('save with an error problem still returns the bytes and lists the error', async () => {
    const { fixture, host } = await mount((h) => h.template.set(BROKEN));
    await waitFor(fixture, () => host.designer().state.markers().length === 1);
    const saved = await host.designer().save();
    expect(saved.template.byteLength).toBeGreaterThan(0);
    expect(saved.problems.map((problem) => problem.code)).toContain('invalid-path');
    expect(saved.problems.every((problem) => problem.severity === 'error')).toBe(true);
    expect(host.changes).toHaveLength(1);
  });

  test('the saved template holds no design view label', async () => {
    const { fixture, host } = await mount((h) => h.template.set(SALES));
    await waitFor(fixture, () => labels().length > 0);
    const saved = await host.designer().save();
    const designed = engine(host);
    host.designer().state.designer()!.setDesignView(false);
    await settle(fixture);
    expect(new Uint8Array(await designed.save())).toEqual(saved.template);
  });

  test('the context menu in a table has the table rows of the text editor', async () => {
    const { fixture, host } = await mount((h) => h.template.set(TABLE));
    const editor = engine(host);
    const surface = editor.surface!;
    const paragraphId = surface.session.paragraphIds()[1]!;
    surface.setSelection({ anchor: { paragraphId, offset: 1 }, head: { paragraphId, offset: 1 } });
    await settle(fixture);
    expect(editor.snapshot().table).not.toBeNull();

    const frame = document.querySelector('[data-testid="docx-report-designer"]')!;
    await rightClick(scrollerOf(frame));
    const slots = contextMenuSlots(frame);
    for (const slot of [
      'table.insertRowBelow',
      'table.insertColumnRight',
      'table.mergeCells',
      'table.splitCell',
      'table.deleteRow',
      'table.deleteTable',
    ]) {
      expect(slots).toContain(slot);
    }

    const before = surface.session.paragraphIds().length;
    contextMenuPanel(frame)!
      .querySelector<HTMLElement>('[data-slot="table.insertRowBelow"]')!
      .click();
    await settle(fixture);
    expect(contextMenuPanel(frame)).toBeNull();
    expect(surface.session.paragraphIds()).toHaveLength(before + 1);
  });

  test('in a list row band the context menu inserts a row into the band', async () => {
    const { fixture, host } = await mount((h) => h.template.set(LIST_TABLE));
    const editor = engine(host);
    const surface = editor.surface!;
    // Paragraphs: Before, Name, Total, name, total, and the paragraph after the table.
    const paragraphId = surface.session.paragraphIds()[3]!;
    surface.setSelection({ anchor: { paragraphId, offset: 1 }, head: { paragraphId, offset: 1 } });
    await settle(fixture);

    const frame = document.querySelector('[data-testid="docx-report-designer"]')!;
    await rightClick(scrollerOf(frame));
    const row = (slot: string) =>
      contextMenuPanel(frame)!.querySelector<HTMLElement>(`[data-slot="${slot}"]`)!;
    for (const slot of ['table.insertRowBelow', 'table.deleteRow', 'table.splitCell']) {
      expect(row(slot).getAttribute('aria-disabled')).not.toBe('true');
    }
    row('table.insertRowBelow').click();
    await settle(fixture);

    // The new row is a second row of the band: the caret is in it, and a field there resolves
    // in the list scope.
    expect(surface.session.paragraphIds()).toHaveLength(8);
    const result = host.designer().state.designer()!.insertTemplateMarker({
      kind: 'field',
      path: 'items[].note',
    });
    expect(result.ok).toBe(true);
    await settle(fixture);
    const note = host
      .designer()
      .state.markers()
      .find((marker) => marker.path === 'note');
    expect(note?.scope).toBe('items[]');
  });
});

// Format > **Grid** and the shown grid (`report-designer-snap-grid` tasks 2.1 to 2.3).
@Component({
  selector: 'spec-report-designer-grid-host',
  imports: [DocxReportDesignerComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-report-designer
    [template]="template"
    [sampleData]="sampleData"
    [snap]="snap()"
    [(showGrid)]="showGrid"
  />`,
})
class GridHost {
  readonly template = COMPANY;
  readonly sampleData = { company: 'ACME' };
  readonly snap = signal<DocxEditorSnapInput>(undefined);
  readonly showGrid = signal(true);
  readonly designer = viewChild.required(DocxReportDesignerComponent);
}

@Component({
  selector: 'spec-report-designer-default-grid-host',
  imports: [DocxReportDesignerComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-report-designer [template]="template" [sampleData]="sampleData" />`,
})
class DefaultGridHost {
  readonly template = COMPANY;
  readonly sampleData = { company: 'ACME' };
  readonly designer = viewChild.required(DocxReportDesignerComponent);
}

async function mountGrid(
  setup: (host: GridHost) => void = () => {}
): Promise<{ fixture: ComponentFixture<GridHost>; host: GridHost }> {
  const fixture = TestBed.createComponent(GridHost);
  setup(fixture.componentInstance);
  document.body.append(fixture.nativeElement as HTMLElement);
  await settle(fixture);
  await waitFor(fixture, () => fixture.componentInstance.designer().state.designer() !== null);
  await settle(fixture);
  return { fixture, host: fixture.componentInstance };
}

/** The grid layers of the design pages. */
function designGrids(): HTMLElement[] {
  return [
    ...document.querySelectorAll<HTMLElement>('.docx-report-designer-editor .docx-column-grid'),
  ];
}

/** Format > **Grid** of the design editor. Opens the Format menu when it is closed. */
async function gridToggle(fixture: ComponentFixture<unknown>): Promise<HTMLButtonElement> {
  const selector = '[data-testid="docx-report-designer-grid"]';
  const shown = document.querySelector<HTMLButtonElement>(selector);
  if (shown) return shown;
  document
    .querySelector<HTMLButtonElement>(
      '.docx-report-designer-editor [data-menu="format"] .docx-menubar__trigger'
    )!
    .click();
  await settle(fixture);
  return document.querySelector<HTMLButtonElement>(selector)!;
}

/** The `snap` input of the design editor, after its transform. */
function innerSnap(host: GridHost): DocxEditorResolvedSnapOptions | null {
  return (host.designer() as unknown as { editorRef(): DocxEditorComponent }).editorRef().snap();
}

describe('docx-report-designer grid', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('the grid is off by default, and Format > Grid has no toggle outside the menu', async () => {
    const fixture = TestBed.createComponent(DefaultGridHost);
    document.body.append(fixture.nativeElement as HTMLElement);
    await settle(fixture);
    const designer = fixture.componentInstance.designer;
    await waitFor(fixture, () => designer().state.designer() !== null);
    await settle(fixture);
    expect(designer().showGrid()).toBe(false);
    expect(designGrids()).toEqual([]);
    expect(
      document.querySelector(
        '[data-testid="docx-report-designer-modebar"] [data-testid="docx-report-designer-grid"]'
      )
    ).toBeNull();

    const toggle = await gridToggle(fixture);
    expect(toggle.closest('[data-menu="format"]')).not.toBeNull();
    expect(toggle.getAttribute('aria-checked')).toBe('false');
    toggle.click();
    await settle(fixture);
    expect(designer().showGrid()).toBe(true);
    expect(designGrids().length).toBeGreaterThan(0);
    expect(document.querySelector('[data-testid="docx-report-designer-grid"]')).toBeNull();
  });

  test('with no column grid from the host, design view shows the default grid', async () => {
    const { fixture, host } = await mountGrid();
    const [layer] = designGrids();
    expect(layer).toBeDefined();
    expect(layer!.querySelectorAll('.docx-column-grid-column')).toHaveLength(24);
    expect(layer!.querySelectorAll('.docx-column-grid-rows')).toHaveLength(1);
    expect(host.designer().state.shownGrid()).toEqual({
      columns: 12,
      gutterPt: 12,
      rowPitchPt: 18,
    });
    const toggle = await gridToggle(fixture);
    expect(toggle.getAttribute('aria-checked')).toBe('true');
    expect(toggle.getAttribute('aria-disabled')).toBeNull();
    expect(toggle.querySelector('svg')).not.toBeNull();
  });

  test('the column grid of the snap input is the shown grid', async () => {
    const columnGrid = { columns: 4, gutterPt: 6 };
    await mountGrid((host) => host.snap.set({ columnGrid }));
    const [layer] = designGrids();
    expect(layer!.querySelectorAll('.docx-column-grid-column')).toHaveLength(8);
    expect(layer!.querySelectorAll('.docx-column-grid-rows')).toHaveLength(0);
  });

  test('the preview shows no grid, and design view shows it again', async () => {
    const { fixture, host } = await mountGrid();
    expect(designGrids().length).toBeGreaterThan(0);

    await host.designer().showPreview();
    await settle(fixture);
    expect(host.designer().view()).toBe('preview');
    expect(host.designer().state.shownGrid()).toBeNull();
    expect(document.querySelectorAll('.docx-column-grid')).toHaveLength(0);

    host.designer().showDesign();
    await settle(fixture);
    expect(designGrids().length).toBeGreaterThan(0);
    expect(host.showGrid()).toBe(true);
  });

  test('snap false shows no grid and disables the toggle with its reason', async () => {
    const { fixture, host } = await mountGrid((host) => host.snap.set(false));
    expect(designGrids()).toEqual([]);
    const toggle = await gridToggle(fixture);
    expect(toggle.getAttribute('aria-disabled')).toBe('true');
    expect(toggle.getAttribute('aria-checked')).toBe('false');
    expect(toggle.title).toBe('Snapping is off, so the grid does not show.');
    toggle.click();
    await settle(fixture);
    expect(host.showGrid()).toBe(true);
    expect(innerSnap(host)).toBeNull();
  });

  test('the toggle hides and shows the grid, updates the host, and changes no document', async () => {
    const { fixture, host } = await mountGrid();
    const editor = engine(host);
    const before = new Uint8Array(await editor.save());

    (await gridToggle(fixture)).click();
    await settle(fixture);
    expect(host.showGrid()).toBe(false);
    expect((await gridToggle(fixture)).getAttribute('aria-checked')).toBe('false');
    expect(designGrids()).toEqual([]);

    (await gridToggle(fixture)).click();
    await settle(fixture);
    expect(host.showGrid()).toBe(true);
    expect(designGrids().length).toBeGreaterThan(0);

    expect(editor.snapshot().canUndo).toBe(false);
    expect(new Uint8Array(await editor.save())).toEqual(before);
  });

  test('a showGrid of false from the host hides the grid', async () => {
    const { fixture, host } = await mountGrid();
    host.showGrid.set(false);
    await settle(fixture);
    expect(designGrids()).toEqual([]);
    expect((await gridToggle(fixture)).getAttribute('aria-checked')).toBe('false');
  });

  test('the design editor snaps to the shown grid, and a hidden grid gives the host snap back', async () => {
    const hostSnap = { lines: false, thresholdPx: 4 };
    const { fixture, host } = await mountGrid((host) => host.snap.set(hostSnap));
    expect(host.designer().state.effectiveSnap()).toEqual({
      lines: false,
      thresholdPx: 4,
      columnGrid: { columns: 12, gutterPt: 12, rowPitchPt: 18 },
    });
    expect(innerSnap(host)).toEqual({
      ...snapOption(hostSnap),
      columnGrid: { columns: 12, gutterPt: 12, rowPitchPt: 18 },
    });

    host.showGrid.set(false);
    await settle(fixture);
    expect(host.designer().state.effectiveSnap()).toBe(hostSnap);
    expect(innerSnap(host)).toEqual(snapOption(hostSnap));
    expect(innerSnap(host)!.columnGrid).toBeNull();

    const columnGrid = { columns: 6, gutterPt: 8 };
    host.snap.set({ columnGrid });
    host.showGrid.set(true);
    await settle(fixture);
    expect(innerSnap(host)!.columnGrid).toBe(columnGrid);
  });
});
