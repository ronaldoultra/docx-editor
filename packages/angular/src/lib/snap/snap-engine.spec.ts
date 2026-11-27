// Task 4.4: the engine side of snapping and text box placement, through the public `query` and
// `exec` against the core `dist`. The scenarios of `drawing-snap-alignment` (margin, no target,
// per axis, same-line boxes, excluded id, drawing grid, hostile grid values, column grid, tie
// order, bypass) and of `text-box-placement` (the planned box, the margin position, undo,
// refusals, clamping, a text change, save and reopen). Every spec runs zoneless.
import { ChangeDetectionStrategy, Component, signal, viewChild } from '@angular/core';
import { TestBed } from '@angular/core/testing';
import type { DrawingSnapOptions, DrawingSnapResult } from '@docx-editor.dev/core';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { strFromU8, unzipSync } from 'fflate';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { docx, headerDocx, paragraph, settingsDocx } from '../../testing/docx';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import { DocxEditorComponent } from '../docx-editor.component';

const BODY = paragraph('Cláusula padrão') + paragraph('Second paragraph');
const PAGE_LEFT = 100;
const PAGE_TOP = 50;
const EMU_PER_POINT = 12_700;
/** A point 77 pt into the first page: inside the first paragraph, past the 72 pt margins. */
const FIRST_PARAGRAPH = { clientX: PAGE_LEFT + (77 * 4) / 3, clientY: PAGE_TOP + (77 * 4) / 3 };
const OUTSIDE = { clientX: PAGE_LEFT - 80, clientY: PAGE_TOP - 40 };

const NOTHING: DrawingSnapOptions = {
  lines: false,
  objects: false,
  page: false,
  drawingGrid: false,
  columnGrid: null,
  thresholdPt: 4,
};

@Component({
  selector: 'spec-snap-engine-host',
  imports: [DocxEditorComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor [document]="bytes()" />`,
})
class SnapHost {
  readonly bytes = signal<Uint8Array>(docx(BODY));
  readonly packaged = viewChild.required(DocxEditorComponent);
  editor(): DocxEditorInstance {
    return engineOf(this.packaged().getEditor());
  }
}

async function mount(bytes: Uint8Array = docx(BODY)) {
  const fixture = TestBed.createComponent(SnapHost);
  fixture.componentInstance.bytes.set(bytes);
  const container = fixture.nativeElement as HTMLElement;
  document.body.append(container);
  await settle(fixture);
  const editor = fixture.componentInstance.editor();
  editor.setZoom(1);
  const pages = container.querySelector<HTMLElement>('.docx-pages');
  if (pages) pages.getBoundingClientRect = () => new DOMRect(PAGE_LEFT, PAGE_TOP, 1000, 2000);
  await settle(fixture, 2);
  return { fixture, editor };
}

/** The margin box of page `index`, in points from the page corner. */
function marginBox(editor: DocxEditorInstance, index = 0) {
  const page = editor.surface!.layout().pages[index]!;
  return {
    left: page.contentBox.x - page.box.x,
    top: page.contentBox.y - page.box.y,
    width: page.contentBox.width,
    height: page.contentBox.height,
    pageWidth: page.box.width,
    pageHeight: page.box.height,
  };
}

function snap(
  editor: DocxEditorInstance,
  box: { leftPt: number; topPt: number; widthPt: number; heightPt: number },
  options: Partial<DrawingSnapOptions>,
  excludeDrawingNodeId?: string
): DrawingSnapResult {
  return editor.query({
    type: 'snapDrawingBox',
    pageIndex: 0,
    box,
    options: { ...NOTHING, ...options },
    ...(excludeDrawingNodeId ? { excludeDrawingNodeId } : {}),
  });
}

/** The laid-out floating boxes, in points from the page corner. */
function laidOutBoxes(editor: DocxEditorInstance) {
  return editor.surface!.layout().pages.flatMap((page, pageIndex) =>
    (page.anchoredDrawings ?? []).map((drawing) => ({
      pageIndex,
      drawingNodeId: drawing.drawingNodeId,
      left: drawing.x + page.contentBox.x - page.box.x,
      top: drawing.y + page.contentBox.y - page.box.y,
      width: drawing.width,
      height: drawing.height,
    }))
  );
}

/** Insert a text box anchored at the first paragraph at a margin-relative position. */
async function placeBox(
  view: Awaited<ReturnType<typeof mount>>,
  position: { leftPt: number; topPt: number }
) {
  const result = view.editor.exec({ type: 'insertTextBox', at: FIRST_PARAGRAPH, position });
  expect(result.ok).toBe(true);
  view.editor.surface!.setActiveScope({ kind: 'body' });
  await settle(view.fixture, 2);
  const boxes = laidOutBoxes(view.editor);
  expect(boxes).toHaveLength(1);
  return boxes[0]!;
}

async function documentXml(editor: DocxEditorInstance): Promise<string> {
  const files = unzipSync(new Uint8Array(await editor.save()));
  return strFromU8(files['word/document.xml']!);
}

async function settingsXml(editor: DocxEditorInstance): Promise<string> {
  const files = unzipSync(new Uint8Array(await editor.save()));
  return strFromU8(files['word/settings.xml']!);
}

function gridDocx(settings: string): Uint8Array {
  return settingsDocx(settings, BODY);
}

describe('snapDrawingBox', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('a box near a margin snaps to it and keeps its size', async () => {
    const { editor } = await mount();
    const margin = marginBox(editor);
    const result = snap(
      editor,
      { leftPt: margin.left + 3, topPt: 400.5, widthPt: 50, heightPt: 30 },
      { page: true }
    );
    expect(result.box).toEqual({ leftPt: margin.left, topPt: 400.5, widthPt: 50, heightPt: 30 });
    expect(result.guides).toEqual([
      { axis: 'x', positionPt: margin.left, fromPt: 0, toPt: margin.pageHeight, kind: 'page' },
    ]);
  });

  test('a box far from all targets does not move and has no guides', async () => {
    const { editor } = await mount();
    const box = { leftPt: 200.5, topPt: 400.5, widthPt: 10, heightPt: 10 };
    const result = snap(editor, box, { page: true, objects: true, thresholdPt: 2 });
    expect(result).toEqual({ box, guides: [] });
  });

  test('each axis snaps on its own', async () => {
    const { editor } = await mount();
    const margin = marginBox(editor);
    const result = snap(
      editor,
      { leftPt: margin.left - 2, topPt: 400.5, widthPt: 10, heightPt: 10 },
      { page: true, thresholdPt: 3 }
    );
    expect(result.box.leftPt).toBe(margin.left);
    expect(result.box.topPt).toBe(400.5);
    expect(result.guides.map((guide) => guide.axis)).toEqual(['x']);
  });

  test('a box aligns with the top of a body text line', async () => {
    const { editor } = await mount();
    const page = editor.surface!.layout().pages[0]!;
    const fragment = page.fragments.find((f) => f.kind === 'paragraph')!;
    const line = fragment.kind === 'paragraph' ? fragment.lines[0]! : null;
    const lineTop = line!.box.y + page.contentBox.y - page.box.y;
    const result = snap(
      editor,
      { leftPt: 300, topPt: lineTop + 1, widthPt: 10, heightPt: 60 },
      { lines: true, thresholdPt: 2 }
    );
    expect(result.box.topPt).toBeCloseTo(lineTop, 6);
    expect(result.guides[0]?.kind).toBe('line');
  });

  test('two boxes align on the same line, with a guide over both', async () => {
    const view = await mount();
    const first = await placeBox(view, { leftPt: 0, topPt: 128 });
    const result = snap(
      view.editor,
      { leftPt: 400, topPt: first.top + 2, widthPt: 40, heightPt: 40 },
      { objects: true }
    );
    expect(result.box.topPt).toBeCloseTo(first.top, 6);
    expect(result.guides).toHaveLength(1);
    const guide = result.guides[0]!;
    expect(guide).toMatchObject({ axis: 'y', kind: 'object' });
    expect(guide.positionPt).toBeCloseTo(first.top, 6);
    expect(guide.fromPt).toBeCloseTo(first.left, 6);
    expect(guide.toPt).toBeCloseTo(440, 6);
  });

  test('the moving box is not its own target', async () => {
    const view = await mount();
    const first = await placeBox(view, { leftPt: 0, topPt: 128 });
    const box = { leftPt: 400.5, topPt: first.top + 2, widthPt: 40, heightPt: 40 };
    const result = snap(view.editor, box, { objects: true }, first.drawingNodeId);
    expect(result).toEqual({ box, guides: [] });
  });

  test('a box snaps to the drawing grid of settings.xml', async () => {
    const { editor } = await mount(gridDocx('<w:drawingGridHorizontalSpacing w:val="180"/>'));
    const margin = marginBox(editor);
    const result = snap(
      editor,
      { leftPt: margin.left + 27 + 2, topPt: 400.5, widthPt: 4, heightPt: 10 },
      { drawingGrid: true, thresholdPt: 2.5 }
    );
    expect(result.box.leftPt).toBeCloseTo(margin.left + 27, 6);
    expect(result.guides).toEqual([
      expect.objectContaining({ axis: 'x', kind: 'grid', fromPt: 400.5, toPt: 410.5 }),
    ]);
  });

  test('the explicit origin applies with doNotUseMarginsForDrawingGridOrigin', async () => {
    const { editor } = await mount(
      gridDocx(
        '<w:drawingGridHorizontalSpacing w:val="200"/>' +
          '<w:doNotUseMarginsForDrawingGridOrigin/>' +
          '<w:drawingGridHorizontalOrigin w:val="100"/>'
      )
    );
    // The grid points are at 5 + 10k pt from the page edge.
    const result = snap(
      editor,
      { leftPt: 126, topPt: 400.5, widthPt: 4, heightPt: 10 },
      { drawingGrid: true, thresholdPt: 1.5 }
    );
    expect(result.box.leftPt).toBeCloseTo(125, 6);
  });

  test('a document without a drawing grid gives no grid points', async () => {
    const { editor } = await mount(gridDocx(''));
    const box = { leftPt: 101, topPt: 400.5, widthPt: 4, heightPt: 10 };
    expect(snap(editor, box, { drawingGrid: true })).toEqual({ box, guides: [] });
  });

  test('hostile grid values give no grid points', async () => {
    for (const value of ['0', '-180', '1.5', '99999999', '1e9', 'NaN', '']) {
      const { editor } = await mount(
        gridDocx(
          `<w:drawingGridHorizontalSpacing w:val="${value}"/>` +
            `<w:drawingGridVerticalSpacing w:val="${value}"/>`
        )
      );
      const box = { leftPt: 101.5, topPt: 400.5, widthPt: 4, heightPt: 10 };
      const started = performance.now();
      expect(snap(editor, box, { drawingGrid: true, thresholdPt: 72 })).toEqual({
        box,
        guides: [],
      });
      expect(performance.now() - started).toBeLessThan(200);
      document.body.replaceChildren();
    }
  });

  test('save keeps the drawing grid settings unchanged', async () => {
    const settings =
      '<w:drawingGridHorizontalSpacing w:val="180"/><w:drawingGridVerticalSpacing w:val="180"/>';
    const view = await mount(gridDocx(settings));
    snap(view.editor, { leftPt: 100, topPt: 100, widthPt: 4, heightPt: 4 }, { drawingGrid: true });
    await placeBox(view, { leftPt: 10, topPt: 10 });
    const saved = await settingsXml(view.editor);
    expect(saved).toContain('<w:drawingGridHorizontalSpacing w:val="180"/>');
    expect(saved).toContain('<w:drawingGridVerticalSpacing w:val="180"/>');
  });

  test('a box snaps to the start of column 7 of a column grid', async () => {
    const { editor } = await mount();
    const margin = marginBox(editor);
    const columnWidth = (margin.width - 11 * 12) / 12;
    const column7 = margin.left + 6 * (columnWidth + 12);
    const result = snap(
      editor,
      { leftPt: column7 + 2, topPt: 400.5, widthPt: 4, heightPt: 10 },
      { columnGrid: { columns: 12, gutterPt: 12 }, thresholdPt: 2.5 }
    );
    expect(result.box.leftPt).toBeCloseTo(column7, 6);
    // No row pitch: the column grid gives no y points.
    expect(result.guides.map((guide) => guide.axis)).toEqual(['x']);
  });

  test('column grid values are clamped to their range', async () => {
    const { editor } = await mount();
    const margin = marginBox(editor);
    // 99 columns clamp to 24 and a negative gutter to 0: columns are width / 24 wide.
    const step = margin.width / 24;
    const result = snap(
      editor,
      { leftPt: margin.left + step + 0.5, topPt: 400.5, widthPt: 0.1, heightPt: 10 },
      { columnGrid: { columns: 99, gutterPt: -5 }, thresholdPt: 1 }
    );
    expect(result.box.leftPt).toBeCloseTo(margin.left + step, 6);
  });

  test('an object wins a tie with a grid point', async () => {
    const view = await mount(gridDocx('<w:drawingGridHorizontalSpacing w:val="180"/>'));
    const margin = marginBox(view.editor);
    // The first box starts 13 pt into the margin box; grid points are 9 pt apart from it.
    const first = await placeBox(view, { leftPt: 13, topPt: 128 });
    expect(first.left).toBeCloseTo(margin.left + 13, 6);
    // 2.5 pt from the box edge (+13) and from the grid point (+18).
    const result = snap(
      view.editor,
      { leftPt: margin.left + 15.5, topPt: 600.5, widthPt: 16, heightPt: 10 },
      { objects: true, drawingGrid: true, thresholdPt: 3 }
    );
    expect(result.box.leftPt).toBeCloseTo(first.left, 6);
    expect(result.guides[0]?.kind).toBe('object');
  });

  test('bypass leaves the box where it is, with no guides', async () => {
    const { editor } = await mount();
    const margin = marginBox(editor);
    const box = { leftPt: margin.left + 1, topPt: margin.top + 1, widthPt: 50, heightPt: 30 };
    const result = snap(editor, box, {
      page: true,
      lines: true,
      objects: true,
      drawingGrid: true,
      bypass: true,
    });
    expect(result).toEqual({ box, guides: [] });
  });

  test('only the column grid snaps when it is the only kind on', async () => {
    const { editor } = await mount();
    const margin = marginBox(editor);
    // Near the margin edge, but the page kind is off: the nearest column start is the margin.
    const result = snap(
      editor,
      { leftPt: margin.left + 1, topPt: margin.top + 1, widthPt: 4, heightPt: 10 },
      { columnGrid: { columns: 2, gutterPt: 0 }, thresholdPt: 2 }
    );
    expect(result.guides).toHaveLength(1);
    expect(result.guides[0]?.kind).toBe('grid');
    expect(result.box.leftPt).toBe(margin.left);
    expect(result.box.topPt).toBe(margin.top + 1);
  });
});

describe('textBoxPlacement and insertTextBox position', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('the planned box is the box that the insert makes, and the query changes nothing', async () => {
    const view = await mount();
    const selection = view.editor.query({ type: 'selection' });
    const before = await documentXml(view.editor);
    const planned = view.editor.query({ type: 'textBoxPlacement', ...FIRST_PARAGRAPH });
    expect(planned).not.toBeNull();
    const margin = marginBox(view.editor);
    expect(planned).toMatchObject({
      pageIndex: 0,
      widthPt: 300,
      heightPt: 90,
      marginLeftPt: margin.left,
      marginTopPt: margin.top,
    });
    expect(view.editor.query({ type: 'selection' })).toEqual(selection);
    expect(await documentXml(view.editor)).toBe(before);

    expect(view.editor.exec({ type: 'insertTextBox', at: FIRST_PARAGRAPH }).ok).toBe(true);
    await settle(view.fixture, 2);
    const [box] = laidOutBoxes(view.editor);
    expect(box!.left).toBeCloseTo(planned!.leftPt, 3);
    expect(box!.top).toBeCloseTo(planned!.topPt, 3);
    expect(box!.width).toBeCloseTo(planned!.widthPt, 3);
  });

  test('fit text plans a box at half the page width', async () => {
    const { editor } = await mount();
    const planned = editor.query({ type: 'textBoxPlacement', ...FIRST_PARAGRAPH, fit: 'text' });
    expect(planned?.widthPt).toBeCloseTo(marginBox(editor).pageWidth / 2, 6);
  });

  test('the planned box is null outside the pages and in a header', async () => {
    const view = await mount();
    expect(view.editor.query({ type: 'textBoxPlacement', ...OUTSIDE })).toBeNull();
    document.body.replaceChildren();
    const header = await mount(headerDocx());
    expect(header.editor.exec({ type: 'editHeaderFooter', position: 'header' }).ok).toBe(true);
    await settle(header.fixture, 2);
    expect(header.editor.query({ type: 'textBoxPlacement', ...FIRST_PARAGRAPH })).toBeNull();
  });

  test('a position anchors the box to the margin at that offset, and one undo removes it', async () => {
    const view = await mount();
    const margin = marginBox(view.editor);
    const box = await placeBox(view, { leftPt: 144, topPt: 90 });
    expect(box.left).toBeCloseTo(margin.left + 144, 6);
    expect(box.top).toBeCloseTo(margin.top + 90, 6);
    const xml = await documentXml(view.editor);
    expect(xml).toContain(
      `<wp:positionH relativeFrom="margin"><wp:posOffset>${144 * EMU_PER_POINT}</wp:posOffset>`
    );
    expect(xml).toContain(
      `<wp:positionV relativeFrom="margin"><wp:posOffset>${90 * EMU_PER_POINT}</wp:posOffset>`
    );
    expect(view.editor.exec({ type: 'undo' }).ok).toBe(true);
    await settle(view.fixture, 2);
    expect(laidOutBoxes(view.editor)).toHaveLength(0);
    expect(await documentXml(view.editor)).not.toContain('<wp:anchor');
  });

  test('a position off the page is moved onto the page', async () => {
    const view = await mount();
    const margin = marginBox(view.editor);
    const box = await placeBox(view, { leftPt: 5000, topPt: -5000 });
    expect(box.left + box.width).toBeLessThanOrEqual(margin.pageWidth + 0.01);
    expect(box.top).toBeGreaterThanOrEqual(-0.01);
  });

  test('a position without a point, or with a value that is not finite, is refused', async () => {
    const view = await mount();
    const before = await documentXml(view.editor);
    const cases = [
      { type: 'insertTextBox' as const, position: { leftPt: 10, topPt: 10 } },
      { type: 'insertTextBox' as const, at: FIRST_PARAGRAPH, position: { leftPt: NaN, topPt: 0 } },
      {
        type: 'insertTextBox' as const,
        at: FIRST_PARAGRAPH,
        position: { leftPt: 0, topPt: Infinity },
      },
    ];
    for (const command of cases) {
      const can = view.editor.can(command);
      expect(can.ok).toBe(false);
      const result = view.editor.exec(command);
      expect(result).toMatchObject({ ok: false, code: 'invalidArgs' });
    }
    expect(await documentXml(view.editor)).toBe(before);
  });

  test('the box keeps its place when a paragraph is added above its anchor', async () => {
    const view = await mount();
    const placed = await placeBox(view, { leftPt: 100, topPt: 200 });
    const count = view.editor.surface!.session.paragraphIds().length;
    const first = view.editor.surface!.session.paragraphIds()[0]!;
    view.editor.surface!.setSelection({
      anchor: { paragraphId: first, offset: 0 },
      head: { paragraphId: first, offset: 0 },
    });
    expect(view.editor.exec({ type: 'paste', text: 'New line above\n' }).ok).toBe(true);
    await settle(view.fixture, 2);
    expect(view.editor.surface!.session.paragraphIds().length).toBe(count + 1);
    const [moved] = laidOutBoxes(view.editor);
    expect(moved!.left).toBeCloseTo(placed.left, 6);
    expect(moved!.top).toBeCloseTo(placed.top, 6);
  });

  test('save and reopen keep the box at the same page position', async () => {
    const view = await mount();
    const placed = await placeBox(view, { leftPt: 144, topPt: 90 });
    const bytes = new Uint8Array(await view.editor.save());
    document.body.replaceChildren();
    const reopened = await mount(bytes);
    const [box] = laidOutBoxes(reopened.editor);
    expect(box!.pageIndex).toBe(placed.pageIndex);
    expect(box!.left).toBeCloseTo(placed.left, 6);
    expect(box!.top).toBeCloseTo(placed.top, 6);
  });
});
