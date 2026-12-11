// Task 6.2: a move drag of an anchored text box snaps through the root snap state, shows the
// guides while it runs, and commits the snapped preview. Every spec runs zoneless.
import { ChangeDetectionStrategy, Component, signal, viewChild } from '@angular/core';
import { TestBed } from '@angular/core/testing';
import { By } from '@angular/platform-browser';
import type { DocxEditorInstance, ImageInteractionSession } from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { docx, paragraph } from '../../testing/docx';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import { DocxEditorComponent } from '../docx-editor.component';
import { DocxSnapGuidesComponent } from '../snap/snap-guides.component';
import type { DocxEditorSnapInput } from '../snap/snap-options';
import { DocxSnapState } from '../snap/snap-state';
import { snapImageDrag } from './image-drag-snap';

const BODY = paragraph('First paragraph') + paragraph('Second paragraph');
const PAGE_LEFT = 100;
const PAGE_TOP = 50;
const SCALE = 4 / 3;
const FIRST_PARAGRAPH = { clientX: PAGE_LEFT + 77 * SCALE, clientY: PAGE_TOP + 77 * SCALE };

@Component({
  selector: 'spec-image-drag-snap-host',
  imports: [DocxEditorComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor [document]="bytes" [snap]="snap()" />`,
})
class DragHost {
  readonly bytes = docx(BODY);
  readonly snap = signal<DocxEditorSnapInput>(undefined);
  readonly packaged = viewChild.required(DocxEditorComponent);
}

async function mount(snap?: DocxEditorSnapInput) {
  const fixture = TestBed.createComponent(DragHost);
  fixture.componentInstance.snap.set(snap);
  const container = fixture.nativeElement as HTMLElement;
  document.body.append(container);
  await settle(fixture);
  const editor = engineOf(fixture.componentInstance.packaged().getEditor());
  editor.setZoom(1);
  const pages = container.querySelector<HTMLElement>('.docx-pages');
  if (pages) pages.getBoundingClientRect = () => new DOMRect(PAGE_LEFT, PAGE_TOP, 1000, 2000);
  // jsdom has no layout: a large scroller keeps the pointer away from the auto-scroll edges.
  const scroller = container.querySelector<HTMLElement>('.docx-editor__scroll-container');
  if (scroller) scroller.getBoundingClientRect = () => new DOMRect(0, 0, 2000, 2000);
  await settle(fixture, 2);
  return { fixture, container, editor };
}

type View = Awaited<ReturnType<typeof mount>>;

/** The laid-out floating boxes, in points from the page corner. */
function boxes(editor: DocxEditorInstance) {
  const page = editor.surface!.layout().pages[0]!;
  return (page.anchoredDrawings ?? []).map((drawing) => ({
    id: drawing.drawingNodeId,
    left: drawing.x + page.contentBox.x - page.box.x,
    top: drawing.y + page.contentBox.y - page.box.y,
  }));
}

/** Insert two margin-anchored boxes: the first at (0, 128), the second at (300, 200). */
async function twoBoxes(view: View) {
  for (const position of [
    { leftPt: 0, topPt: 128 },
    { leftPt: 300, topPt: 200 },
  ]) {
    expect(view.editor.exec({ type: 'insertTextBox', at: FIRST_PARAGRAPH, position }).ok).toBe(
      true
    );
    view.editor.surface!.setActiveScope({ kind: 'body' });
    await settle(view.fixture, 2);
  }
  const [first, second] = boxes(view.editor).sort((a, b) => a.left - b.left);
  return { first: first!, second: second! };
}

/** Select drawing `id` so the overlay shows its frame. */
async function select(view: View, id: string): Promise<HTMLElement> {
  const host = view.editor.surface!.session.paragraphIds()[0]!;
  expect(view.editor.surface!.selectDrawing(id, host)).toBe(true);
  await settle(view.fixture, 2);
  const frame = view.container.querySelector<HTMLElement>('.docx-image-selection-overlay__frame');
  expect(frame).not.toBeNull();
  return frame!;
}

/** A pointer event. jsdom has no `PointerEvent`, so a mouse event carries the pointer fields. */
function pointer(type: string, x: number, y: number, init: MouseEventInit = {}): PointerEvent {
  const event = new MouseEvent(type, {
    bubbles: true,
    cancelable: true,
    button: 0,
    clientX: x,
    clientY: y,
    ...init,
  });
  Object.defineProperties(event, {
    pointerId: { value: 1 },
    pointerType: { value: 'mouse' },
  });
  return event as PointerEvent;
}

/** Press the frame at (300, 300), then move the pointer by (dx, dy) points. */
async function dragBy(view: View, frame: HTMLElement, dx: number, dy: number, alt = false) {
  frame.dispatchEvent(pointer('pointerdown', 300, 300));
  await settle(view.fixture);
  window.dispatchEvent(pointer('pointermove', 300 + dx * SCALE, 300 + dy * SCALE, { altKey: alt }));
  await settle(view.fixture);
  return { x: 300 + dx * SCALE, y: 300 + dy * SCALE };
}

function guides(view: View): HTMLElement[] {
  return [...view.container.querySelectorAll<HTMLElement>('.docx-snap-guides__line')];
}

describe('move drag snapping', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('a box moved near the top of another box lands on the same line', async () => {
    const view = await mount();
    const { first, second } = await twoBoxes(view);
    const frame = await select(view, second.id);
    // Move up so that the top is 2 pt below the top of the first box.
    const end = await dragBy(view, frame, 0, first.top + 2 - second.top);
    const horizontal = guides(view).filter((line) => line.dataset['axis'] === 'y');
    expect(horizontal.length).toBeGreaterThan(0);
    expect(horizontal.some((line) => line.dataset['kind'] === 'object')).toBe(true);

    window.dispatchEvent(pointer('pointerup', end.x, end.y));
    await settle(view.fixture, 2);
    const moved = boxes(view.editor).find((box) => box.id === second.id)!;
    expect(moved.top).toBeCloseTo(first.top, 3);
    expect(moved.left).toBeCloseTo(second.left, 3);
    expect(guides(view)).toHaveLength(0);
  });

  test('Alt places the box at the pointer with no guide', async () => {
    const view = await mount();
    const { first, second } = await twoBoxes(view);
    const frame = await select(view, second.id);
    const dy = first.top + 2 - second.top;
    const end = await dragBy(view, frame, 0, dy, true);
    expect(guides(view)).toHaveLength(0);
    window.dispatchEvent(pointer('pointerup', end.x, end.y, { altKey: true }));
    await settle(view.fixture, 2);
    const moved = boxes(view.editor).find((box) => box.id === second.id)!;
    expect(moved.top).toBeCloseTo(first.top + 2, 1);
  });

  test('[snap]="false" places the box at the pointer with no guide', async () => {
    const view = await mount(false);
    const { first, second } = await twoBoxes(view);
    const frame = await select(view, second.id);
    const end = await dragBy(view, frame, 0, first.top + 2 - second.top);
    expect(guides(view)).toHaveLength(0);
    window.dispatchEvent(pointer('pointerup', end.x, end.y));
    await settle(view.fixture, 2);
    expect(boxes(view.editor).find((box) => box.id === second.id)!.top).toBeCloseTo(
      first.top + 2,
      1
    );
  });

  test('a cancel removes the guides and does not move the box', async () => {
    const view = await mount();
    const { first, second } = await twoBoxes(view);
    const frame = await select(view, second.id);
    const end = await dragBy(view, frame, 0, first.top + 2 - second.top);
    expect(guides(view).length).toBeGreaterThan(0);
    window.dispatchEvent(pointer('pointercancel', end.x, end.y));
    await settle(view.fixture, 2);
    expect(guides(view)).toHaveLength(0);
    expect(boxes(view.editor).find((box) => box.id === second.id)!.top).toBeCloseTo(second.top, 3);
  });

  test('Escape removes the guides', async () => {
    const view = await mount();
    const { first, second } = await twoBoxes(view);
    const frame = await select(view, second.id);
    await dragBy(view, frame, 0, first.top + 2 - second.top);
    const ring = view.container.querySelector<HTMLElement>('.docx-image-selection-overlay')!;
    ring.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));
    await settle(view.fixture, 2);
    expect(guides(view)).toHaveLength(0);
  });
});

describe('snapImageDrag', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  function session(
    id: string,
    bounds: { x: number; y: number },
    position: ImageInteractionSession['startPosition']
  ): ImageInteractionSession {
    return {
      drawingNodeId: id,
      startBounds: { ...bounds, width: 40, height: 40 },
      startWidthEmu: 40 * 12_700,
      startHeightEmu: 40 * 12_700,
      startPosition: position,
      anchorFrameOrigin: null,
      transform: {} as ImageInteractionSession['transform'],
      mode: 'move',
      handle: null,
      preconditions: {} as ImageInteractionSession['preconditions'],
      layoutRevision: 0,
      packageRevision: 0,
      kind: 'anchored',
    } as ImageInteractionSession;
  }

  test('an axis with an alignment keeps the raw delta and shows no guide', async () => {
    const view = await mount();
    const { first } = await twoBoxes(view);
    const page = view.editor.surface!.layout().pages[0]!;
    const frameTop = page.contentBox.y - page.box.y;
    const frameLeft = page.contentBox.x - page.box.x;
    // The box starts 2 pt under the first box, left of it by 3 pt: both axes are near a target.
    const start = { x: first.left - 3 - frameLeft, y: first.top + 2 - frameTop };
    const snap = view.fixture.debugElement
      .query(By.directive(DocxSnapGuidesComponent))
      .injector.get(DocxSnapState);

    const both = snapImageDrag(
      view.editor,
      snap,
      session('moving', start, { mode: 'frame', horizontalEmu: 0, verticalEmu: 0 }),
      0,
      { deltaXPt: 0, deltaYPt: 0 },
      false
    );
    expect(both.deltaYPt).toBeCloseTo(-2, 3);
    expect(both.guides.some((guide) => guide.axis === 'y')).toBe(true);

    const alignedY = snapImageDrag(
      view.editor,
      snap,
      session('moving', start, { mode: 'frame', horizontalEmu: 0 }),
      0,
      { deltaXPt: 0, deltaYPt: 0 },
      false
    );
    expect(alignedY.deltaYPt).toBe(0);
    expect(alignedY.guides.every((guide) => guide.axis === 'x')).toBe(true);

    const noOffsets = snapImageDrag(
      view.editor,
      snap,
      session('moving', start, { mode: 'frame' }),
      0,
      { deltaXPt: 1, deltaYPt: 1 },
      false
    );
    expect(noOffsets).toEqual({ deltaXPt: 1, deltaYPt: 1, pageIndex: 0, guides: [] });
  });
});
