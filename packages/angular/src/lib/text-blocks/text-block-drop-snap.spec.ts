// Tasks 7.1 and 7.2: a text block drag in `'textbox'` mode shows the snapped planned box and its
// guides, and the drop inserts the box at that place, anchored to the margin. Every spec runs
// zoneless.
import { ChangeDetectionStrategy, Component, signal, viewChild } from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import { By } from '@angular/platform-browser';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { strFromU8, unzipSync } from 'fflate';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { docx, paragraph } from '../../testing/docx';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import { DocxEditorComponent } from '../docx-editor.component';
import type { DocxEditorSnapOptions } from '../snap/snap-options';
import type { DocxTextBlock, DocxTextBlockInsertEvent } from './text-block-insert';
import { DocxEditorTextBlocksComponent } from './text-blocks.component';

const BODY = paragraph('Cláusula padrão') + paragraph('Second paragraph');
const PAGE_LEFT = 100;
const PAGE_TOP = 50;
const SCALE = 4 / 3;
const BLOCK: DocxTextBlock = { id: 'greeting', name: 'Greeting', text: 'Hello' };
const OUTSIDE = { x: PAGE_LEFT - 80, y: PAGE_TOP - 40 };
/** Only object targets: a line top or a margin under the pointer cannot win the snap. */
const OBJECTS_ONLY: DocxEditorSnapOptions = { lines: false, page: false, drawingGrid: false };

type Snap = boolean | DocxEditorSnapOptions | undefined;

@Component({
  selector: 'spec-text-block-drop-snap-host',
  imports: [DocxEditorComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor
    [document]="bytes"
    [textBlocks]="{ blocks: [block], defaultOpen: true, insertMode: mode(), snap: snap() }"
    (textBlockInsert)="events.push($event)"
  />`,
})
class DropHost {
  readonly bytes = docx(BODY);
  readonly block = BLOCK;
  readonly mode = signal<'text' | 'textbox'>('textbox');
  readonly snap = signal<Snap>(OBJECTS_ONLY);
  readonly events: DocxTextBlockInsertEvent[] = [];
  readonly packaged = viewChild.required(DocxEditorComponent);
}

/** The protected drag handlers of the pane, which the CDK calls in a browser. */
interface PaneDragHandlers {
  onDragMoved(event: {
    pointerPosition: { x: number; y: number };
    source: { data: DocxTextBlock };
    event: MouseEvent;
  }): void;
  onDragEnded(
    event: { dropPoint: { x: number; y: number }; event: MouseEvent },
    block: DocxTextBlock
  ): void;
}

async function mount(setup: (host: DropHost) => void = () => {}) {
  const fixture = TestBed.createComponent(DropHost);
  setup(fixture.componentInstance);
  const container = fixture.nativeElement as HTMLElement;
  document.body.append(container);
  await settle(fixture);
  const editor = engineOf(fixture.componentInstance.packaged().getEditor());
  editor.setZoom(1);
  const pages = container.querySelector<HTMLElement>('.docx-pages');
  if (pages) pages.getBoundingClientRect = () => new DOMRect(PAGE_LEFT, PAGE_TOP, 1000, 2000);
  await settle(fixture, 2);
  return { fixture, container, editor };
}

type View = Awaited<ReturnType<typeof mount>>;

function pane(fixture: ComponentFixture<DropHost>): PaneDragHandlers {
  return fixture.debugElement.query(By.directive(DocxEditorTextBlocksComponent))
    .componentInstance as PaneDragHandlers;
}

/** A client point in the second paragraph, 77 pt from the left page edge. */
function secondParagraphPoint(editor: DocxEditorInstance): { x: number; y: number } {
  const target = editor.surface!.session.paragraphIds()[1];
  const x = PAGE_LEFT + 77 * SCALE;
  for (let y = PAGE_TOP + 77 * SCALE; y < PAGE_TOP + 600; y += 2) {
    if (editor.positionAtPoint(x, y)?.paragraphId === target) return { x, y };
  }
  throw new Error('no point maps to the second paragraph');
}

/** The laid-out floating boxes of page 1, in points from the page corner. */
function boxes(editor: DocxEditorInstance) {
  const page = editor.surface!.layout().pages[0]!;
  return (page.anchoredDrawings ?? []).map((drawing) => ({
    id: drawing.drawingNodeId,
    left: drawing.x + page.contentBox.x - page.box.x,
    top: drawing.y + page.contentBox.y - page.box.y,
  }));
}

/**
 * Put a first box 200 pt to the right of the box that a drop at `point` plans, and 3 pt lower,
 * anchored to the margin. Returns the planned top and the first box.
 */
async function firstBoxNear(view: View, point: { x: number; y: number }) {
  const at = { clientX: point.x, clientY: point.y };
  const planned = view.editor.query({ type: 'textBoxPlacement', ...at, fit: 'text' })!;
  expect(planned).not.toBeNull();
  const position = {
    leftPt: planned.leftPt - planned.marginLeftPt + 200,
    topPt: planned.topPt - planned.marginTopPt + 3,
  };
  expect(view.editor.exec({ type: 'insertTextBox', at, position, fit: 'text' }).ok).toBe(true);
  view.editor.surface!.setActiveScope({ kind: 'body' });
  await settle(view.fixture, 2);
  const [first] = boxes(view.editor);
  expect(first!.top).toBeCloseTo(planned.topPt + 3, 3);
  return { planned, first: first! };
}

async function drag(view: View, point: { x: number; y: number }, altKey = false) {
  pane(view.fixture).onDragMoved({
    pointerPosition: point,
    source: { data: BLOCK },
    event: new MouseEvent('mousemove', { altKey }),
  });
  await settle(view.fixture, 2);
}

async function drop(view: View, point: { x: number; y: number }, altKey = false) {
  pane(view.fixture).onDragEnded(
    { dropPoint: point, event: new MouseEvent('mouseup', { altKey }) },
    BLOCK
  );
  await settle(view.fixture, 2);
}

function ghost(view: View): HTMLElement | null {
  return view.container.querySelector<HTMLElement>('[data-docx-snap-ghost]');
}

function guides(view: View): HTMLElement[] {
  return [...view.container.querySelectorAll<HTMLElement>('.docx-snap-guides__line')];
}

async function documentXml(editor: DocxEditorInstance): Promise<string> {
  const files = unzipSync(new Uint8Array(await editor.save()));
  return strFromU8(files['word/document.xml']!);
}

describe('text block drag in text box mode', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('the ghost shows the snapped planned box with its guide', async () => {
    const view = await mount();
    const point = secondParagraphPoint(view.editor);
    const { planned } = await firstBoxNear(view, point);
    await drag(view, point);
    const box = ghost(view);
    expect(box).not.toBeNull();
    expect(box!.closest('[data-docx-snap-guides]')!.getAttribute('aria-hidden')).toBe('true');
    expect(Number.parseFloat(box!.style.height)).toBeCloseTo(planned.heightPt * SCALE, 3);
    const rows = guides(view).filter((line) => line.dataset['axis'] === 'y');
    expect(rows.some((line) => line.dataset['kind'] === 'object')).toBe(true);
  });

  test('Alt shows the ghost at the planned place with no guide', async () => {
    const view = await mount();
    const point = secondParagraphPoint(view.editor);
    await firstBoxNear(view, point);
    await drag(view, point, true);
    expect(ghost(view)).not.toBeNull();
    expect(guides(view)).toHaveLength(0);
  });

  test('a point with no planned box shows no ghost and keeps the invalid feedback', async () => {
    const view = await mount();
    await drag(view, OUTSIDE);
    expect(ghost(view)).toBeNull();
    expect(guides(view)).toHaveLength(0);
    const status = view.container.querySelector<HTMLElement>('[data-docx-text-block-drop-status]');
    expect(status!.textContent).not.toBe('');
  });

  test('text mode shows no ghost and no guide', async () => {
    const view = await mount((host) => host.mode.set('text'));
    const point = secondParagraphPoint(view.editor);
    await drag(view, point);
    expect(ghost(view)).toBeNull();
    expect(guides(view)).toHaveLength(0);
  });

  test('a drop removes the ghost and the guides', async () => {
    const view = await mount();
    const point = secondParagraphPoint(view.editor);
    await firstBoxNear(view, point);
    await drag(view, point);
    expect(ghost(view)).not.toBeNull();
    await drop(view, point);
    expect(ghost(view)).toBeNull();
    expect(guides(view)).toHaveLength(0);
  });
});

describe('text block drop in text box mode', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('the new box lands at the top of the near box, anchored to the margin', async () => {
    const view = await mount();
    const point = secondParagraphPoint(view.editor);
    const { first } = await firstBoxNear(view, point);
    await drag(view, point);
    await drop(view, point);
    expect(view.fixture.componentInstance.events.at(-1)?.result).toEqual({ ok: true });
    const added = boxes(view.editor).find((box) => box.id !== first.id)!;
    expect(added.top).toBeCloseTo(first.top, 3);
    const xml = await documentXml(view.editor);
    expect(xml.match(/<wp:positionH relativeFrom="margin">/g)).toHaveLength(2);
    expect(xml.match(/<wp:positionV relativeFrom="margin">/g)).toHaveLength(2);
  });

  test('Alt drops the box at the planned place', async () => {
    const view = await mount();
    const point = secondParagraphPoint(view.editor);
    const { planned, first } = await firstBoxNear(view, point);
    await drop(view, point, true);
    const added = boxes(view.editor).find((box) => box.id !== first.id)!;
    expect(added.top).toBeCloseTo(planned.topPt, 3);
  });

  test('a pane with snap off drops the box at the planned place', async () => {
    const view = await mount((host) => host.snap.set(false));
    const point = secondParagraphPoint(view.editor);
    const { planned, first } = await firstBoxNear(view, point);
    await drag(view, point);
    expect(ghost(view)).not.toBeNull();
    expect(guides(view)).toHaveLength(0);
    await drop(view, point);
    const added = boxes(view.editor).find((box) => box.id !== first.id)!;
    expect(added.top).toBeCloseTo(planned.topPt, 3);
  });

  test('a text mode drop inserts text as before', async () => {
    const view = await mount((host) => host.mode.set('text'));
    const point = secondParagraphPoint(view.editor);
    await drop(view, point);
    expect(view.fixture.componentInstance.events.at(-1)).toMatchObject({
      mode: 'text',
      result: { ok: true },
    });
    expect(boxes(view.editor)).toHaveLength(0);
    expect(await documentXml(view.editor)).toContain('Hello');
  });
});
