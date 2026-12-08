// The drop mode of the **Fields** pane, and a value entry dropped as a field box
// (`report-designer-textbox-fields` tasks 3.2 and 3.3: "Field drop mode", "Field box drag
// feedback", and "Drop a field as a text box"). Every spec runs zoneless.
import { ChangeDetectionStrategy, Component, signal, viewChild } from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import { By } from '@angular/platform-browser';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { strFromU8, unzipSync } from 'fflate';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { docx } from '../../testing/docx';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import type { DocxEditorSnapOptions } from '../snap/snap-options';
import type { DocxReportFieldDropMode } from './field-drop';
import { DocxReportFieldsPaneComponent } from './fields-pane.component';
import { DocxReportDesignerComponent } from './report-designer.component';

const PAGE_LEFT = 100;
const PAGE_TOP = 50;
const SCALE = 4 / 3;
const PLAIN = docx(
  '<w:p><w:r><w:t>Report for </w:t></w:r></w:p>' + '<w:p><w:r><w:t>Second</w:t></w:r></w:p>'
);
const WITH_TABLE = docx(
  '<w:p><w:r><w:t>Before</w:t></w:r></w:p>' +
    '<w:tbl><w:tblGrid><w:gridCol w:w="3600"/></w:tblGrid>' +
    '<w:tr><w:tc><w:p><w:r><w:t>Cell</w:t></w:r></w:p></w:tc></w:tr></w:tbl>' +
    '<w:p><w:r><w:t>After</w:t></w:r></w:p>'
);
const SCHEMA = {
  version: 1,
  fields: { company: { type: 'text' }, 'items[].name': { type: 'text' } },
};
/** Only the column grid: no line, margin, or object can win the snap. */
const GRID_ONLY: DocxEditorSnapOptions = {
  lines: false,
  page: false,
  objects: false,
  drawingGrid: false,
  columnGrid: { columns: 4, gutterPt: 6 },
};

@Component({
  selector: 'spec-report-field-box-drop-host',
  imports: [DocxReportDesignerComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-report-designer
    [template]="template()"
    [schema]="schema"
    [snap]="snap"
    [showGrid]="true"
    [(fieldDropMode)]="mode"
  />`,
})
class BoxDropHost {
  readonly template = signal<Uint8Array>(PLAIN);
  readonly schema = SCHEMA;
  readonly snap = GRID_ONLY;
  mode: DocxReportFieldDropMode = 'text';
  readonly designer = viewChild.required(DocxReportDesignerComponent);
}

type Point = { readonly x: number; readonly y: number };

/** The protected drag handlers of the pane, which the CDK calls in a browser. */
interface PaneDragHandlers {
  onDragMoved(event: { pointerPosition: Point; event?: MouseEvent }, row: unknown): void;
  onDragEnded(event: { dropPoint: Point; event?: MouseEvent }, row: unknown): void;
  rows(): readonly { key: string }[];
}

async function waitFor(
  fixture: ComponentFixture<unknown>,
  condition: () => boolean,
  rounds = 40
): Promise<void> {
  for (let round = 0; round < rounds && !condition(); round += 1) await settle(fixture, 1);
  expect(condition()).toBe(true);
}

async function mount(setup: (host: BoxDropHost) => void = () => {}) {
  const fixture = TestBed.createComponent(BoxDropHost);
  setup(fixture.componentInstance);
  const container = fixture.nativeElement as HTMLElement;
  document.body.append(container);
  await settle(fixture);
  const host = fixture.componentInstance;
  await waitFor(
    fixture,
    () => host.designer().state.designer() !== null && host.designer().state.catalog() !== null
  );
  const editor = engineOf(
    (host.designer() as unknown as { editorRef(): { getEditor(): DocxEditorInstance } })
      .editorRef()
      .getEditor()
  );
  editor.setZoom(1);
  const pages = container.querySelector<HTMLElement>('.docx-report-designer-editor .docx-pages');
  if (pages) pages.getBoundingClientRect = () => new DOMRect(PAGE_LEFT, PAGE_TOP, 1000, 2000);
  await settle(fixture, 2);
  return { fixture, container, host, editor };
}

type View = Awaited<ReturnType<typeof mount>>;

function pane(view: View): PaneDragHandlers {
  return view.fixture.debugElement.query(By.directive(DocxReportFieldsPaneComponent))
    .componentInstance as PaneDragHandlers;
}

function paneRow(view: View, key: string): unknown {
  const found = pane(view)
    .rows()
    .find((candidate) => candidate.key === key);
  if (!found) throw new Error(`no row ${key}`);
  return found;
}

function row(key: string): HTMLElement {
  const item = document.querySelector<HTMLElement>(`[role=treeitem][data-key="${key}"]`);
  if (!item) throw new Error(`no row ${key}`);
  return item;
}

function modeOption(mode: DocxReportFieldDropMode): HTMLButtonElement {
  return document.querySelector<HTMLButtonElement>(`[data-docx-field-drop-mode="${mode}"]`)!;
}

const paneStatus = (): string =>
  document
    .querySelector<HTMLElement>('[data-testid=docx-report-fields-pane] [role=status]')!
    .textContent!.trim();

async function drag(view: View, key: string, point: Point, altKey = false): Promise<void> {
  pane(view).onDragMoved(
    { pointerPosition: point, event: new MouseEvent('mousemove', { altKey }) },
    paneRow(view, key)
  );
  await settle(view.fixture, 2);
}

async function drop(view: View, key: string, point: Point, altKey = false): Promise<void> {
  pane(view).onDragEnded(
    { dropPoint: point, event: new MouseEvent('mouseup', { altKey }) },
    paneRow(view, key)
  );
  await settle(view.fixture, 2);
}

/** The margin box of page 1 and its column edges of `GRID_ONLY`, in points from the page corner. */
function gridOf(editor: DocxEditorInstance): { marginLeft: number; edges: number[] } {
  const page = editor.surface!.layout().pages[0]!;
  const marginLeft = page.contentBox.x - page.box.x;
  const { columns, gutterPt } = GRID_ONLY.columnGrid!;
  const width = (page.contentBox.width - (columns - 1) * gutterPt) / columns;
  const edges: number[] = [];
  for (let column = 0; column < columns; column += 1) {
    const left = marginLeft + column * (width + gutterPt);
    edges.push(left, left + width);
  }
  return { marginLeft, edges };
}

/** A client point on the paragraph `index`, `leftPt` from the left page edge. */
function pointOn(editor: DocxEditorInstance, index: number, leftPt: number): Point {
  const target = editor.surface!.session.paragraphIds()[index];
  const x = PAGE_LEFT + leftPt * SCALE;
  for (let y = PAGE_TOP + 40 * SCALE; y < PAGE_TOP + 900; y += 2) {
    if (editor.positionAtPoint(x, y)?.paragraphId === target) return { x, y };
  }
  throw new Error(`no point maps to paragraph ${index}`);
}

/** The laid-out floating boxes of page 1, in points from the page corner. */
function boxes(editor: DocxEditorInstance): { left: number; top: number }[] {
  const page = editor.surface!.layout().pages[0]!;
  return (page.anchoredDrawings ?? []).map((drawing) => ({
    left: drawing.x + page.contentBox.x - page.box.x,
    top: drawing.y + page.contentBox.y - page.box.y,
  }));
}

async function documentXml(editor: DocxEditorInstance): Promise<string> {
  const files = unzipSync(new Uint8Array(await editor.save()));
  return strFromU8(files['word/document.xml']!);
}

function ghost(view: View): HTMLElement | null {
  return view.container.querySelector<HTMLElement>('[data-docx-snap-ghost]');
}

describe('docx-report-designer field drop mode (task 3.2)', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('the mode is "In the text" by default', async () => {
    const view = await mount();
    expect(view.host.mode).toBe('text');
    const group = document.querySelector('[data-testid=docx-report-field-drop-mode]')!;
    expect(group.getAttribute('role')).toBe('radiogroup');
    expect(group.getAttribute('aria-label')).toBe('Drop fields');
    expect(modeOption('text').getAttribute('aria-checked')).toBe('true');
    expect(modeOption('text').textContent!.trim()).toBe('In the text');
    expect(modeOption('textbox').getAttribute('aria-checked')).toBe('false');
    expect(modeOption('textbox').textContent!.trim()).toBe('Text box');
  });

  test('a pick in the pane sets the host binding, and changes no document or selection', async () => {
    const view = await mount();
    const before = await documentXml(view.editor);
    const selection = view.editor.getSelectionRange();
    modeOption('textbox').click();
    await settle(view.fixture, 2);
    expect(view.host.mode).toBe('textbox');
    expect(modeOption('textbox').getAttribute('aria-checked')).toBe('true');
    expect(await documentXml(view.editor)).toBe(before);
    expect(view.editor.getSelectionRange()).toEqual(selection);
  });

  test('a host value sets the pane', async () => {
    const view = await mount((host) => (host.mode = 'textbox'));
    expect(modeOption('textbox').getAttribute('aria-checked')).toBe('true');
    expect(view.host.mode).toBe('textbox');
  });

  test('a list entry does not drag in text box mode, and says why', async () => {
    const view = await mount();
    const draggable = (key: string) => !row(key).classList.contains('cdk-drag-disabled');
    expect(draggable('items')).toBe(true);
    expect(row('items').getAttribute('title')).toBeNull();
    modeOption('textbox').click();
    await settle(view.fixture, 2);
    expect(draggable('items')).toBe(false);
    expect(row('items').getAttribute('title')).toBe(
      'A list cannot go in a text box. Select In the text to drop it.'
    );
    expect(draggable('company')).toBe(true);
  });
});

describe('docx-report-designer field box drop (task 3.3)', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => {
    document.body.replaceChildren();
    // A spec can give jsdom a hit test; the next spec has none.
    Reflect.deleteProperty(document, 'elementFromPoint');
  });

  test('a drag shows the planned box; the drop removes it', async () => {
    const view = await mount((host) => (host.mode = 'textbox'));
    const point = pointOn(view.editor, 1, gridOf(view.editor).marginLeft + 3);
    await drag(view, 'company', point);
    expect(ghost(view)).not.toBeNull();
    await drop(view, 'company', point);
    expect(ghost(view)).toBeNull();
  });

  test('a valid drop inserts one box with the field, on the grid, in one undo step', async () => {
    const view = await mount((host) => (host.mode = 'textbox'));
    const { marginLeft, edges } = gridOf(view.editor);
    let focusCalls = 0;
    const focus = view.editor.focus.bind(view.editor);
    view.editor.focus = (scope) => {
      focusCalls += 1;
      return focus(scope);
    };
    // The planned box starts 3 pt right of the first column line.
    const point = pointOn(view.editor, 1, marginLeft + 3);
    await drag(view, 'company', point);
    await drop(view, 'company', point);
    expect(paneStatus()).toBe('');
    expect(focusCalls).toBe(1);
    const [box, ...others] = boxes(view.editor);
    expect(others).toHaveLength(0);
    expect(box!.left).toBeCloseTo(marginLeft, 3);
    expect(edges.some((edge) => Math.abs(edge - box!.left) < 0.01)).toBe(true);
    const xml = await documentXml(view.editor);
    expect(xml.match(/<w:txbxContent>/g)?.length ?? 0).toBeGreaterThan(0);
    expect(xml).toContain('w:val="dx:field:company"');
    expect(xml).toContain('<a:spAutoFit/>');
    // One undo removes the box and the field.
    expect(view.editor.exec({ type: 'undo' }).ok).toBe(true);
    await settle(view.fixture, 2);
    expect(boxes(view.editor)).toHaveLength(0);
    expect(await documentXml(view.editor)).not.toContain('dx:field:company');
  });

  test('Alt drops the box at the unsnapped place', async () => {
    const view = await mount((host) => (host.mode = 'textbox'));
    const { marginLeft } = gridOf(view.editor);
    const point = pointOn(view.editor, 1, marginLeft + 3);
    const planned = view.editor.query({
      type: 'textBoxPlacement',
      clientX: point.x,
      clientY: point.y,
      fit: 'text',
    })!;
    await drop(view, 'company', point, true);
    const [box] = boxes(view.editor);
    expect(box!.left).toBeCloseTo(planned.leftPt, 3);
    expect(box!.left).not.toBeCloseTo(marginLeft, 1);
  });

  test('a drag over a table outlines it with the reason, and the drop changes nothing', async () => {
    const view = await mount((host) => {
      host.template.set(WITH_TABLE);
      host.mode = 'textbox';
    });
    const cell = view.container.querySelector<HTMLElement>('.docx-table-cell');
    expect(cell).not.toBeNull();
    const point = pointOn(view.editor, 1, gridOf(view.editor).marginLeft + 20);
    // jsdom has no hit test: the pointer is over the painted cell.
    document.elementFromPoint = () => cell;
    const before = await documentXml(view.editor);
    const selection = view.editor.getSelectionRange();
    await drag(view, 'company', point);
    const status = document.querySelector<HTMLElement>('[data-docx-field-drop-status]')!;
    expect(status.textContent!.trim()).toBe('You cannot insert text boxes inside a table');
    expect(document.querySelector('[data-docx-field-drop-invalid-rect]')).not.toBeNull();
    expect(ghost(view)).toBeNull();
    await drop(view, 'company', point);
    expect(paneStatus()).toBe('You cannot insert text boxes inside a table');
    expect(await documentXml(view.editor)).toBe(before);
    expect(view.editor.getSelectionRange()).toEqual(selection);
  });

  test('a field box in text mode drops as before, into the text', async () => {
    const view = await mount();
    const point = pointOn(view.editor, 1, gridOf(view.editor).marginLeft + 3);
    await drop(view, 'company', point);
    expect(boxes(view.editor)).toHaveLength(0);
    const xml = await documentXml(view.editor);
    expect(xml).toContain('w:val="dx:field:company"');
    expect(xml).not.toContain('<w:txbxContent>');
  });
});
