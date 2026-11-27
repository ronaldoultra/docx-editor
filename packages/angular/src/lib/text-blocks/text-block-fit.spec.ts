// Task 8.6: the text box that `'textbox'` mode inserts takes the size of its text. A short block,
// a long block at half the page width, the widest paragraph, typing that keeps the width, a tall
// box near the page bottom, a block without content, the toolbar text box without `fit`, a
// refused fit, and five undo steps. Every spec runs zoneless.
import { ChangeDetectionStrategy, Component, viewChild } from '@angular/core';
import { TestBed } from '@angular/core/testing';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { strFromU8, unzipSync } from 'fflate';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { docx, paragraph } from '../../testing/docx';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import { DocxEditorComponent } from '../docx-editor.component';
import type { DocxTextBlock } from './text-block-insert';

const EMU_PER_POINT = 12_700;
/** Half the width of a Letter page (612 pt), in EMU. */
const HALF_PAGE_EMU = 306 * EMU_PER_POINT;
/** The engine default text box: `min(300 pt, column width)` wide and 90 pt high. */
const DEFAULT_WIDTH_EMU = 300 * EMU_PER_POINT;
const DEFAULT_HEIGHT_EMU = 90 * EMU_PER_POINT;

const SHORT: DocxTextBlock = { id: 'short', name: 'Nome', text: 'Nome:' };
const WIDE: DocxTextBlock = { id: 'wide', name: 'Nascimento', text: 'Data de nascimento:' };
const TWO_PARAGRAPHS: DocxTextBlock = {
  id: 'two',
  name: 'Dados',
  text: 'Nome:\nData de nascimento:',
};
const LONG: DocxTextBlock = {
  id: 'long',
  name: 'Cláusula',
  text: Array.from({ length: 30 }, () => 'cláusula').join(' '),
};

@Component({
  selector: 'spec-text-block-fit-host',
  imports: [DocxEditorComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor [document]="bytes" />`,
})
class FitHost {
  bytes = docx(paragraph('Cláusula padrão') + paragraph('Second paragraph'));
  readonly packaged = viewChild.required(DocxEditorComponent);
  editor(): DocxEditorInstance {
    return engineOf(this.packaged().getEditor());
  }
}

/** Mount the editor with the caret in paragraph `caretIndex` (default the first). */
async function mount(bytes?: Uint8Array, caretIndex = 0) {
  const fixture = TestBed.createComponent(FitHost);
  if (bytes) fixture.componentInstance.bytes = bytes;
  document.body.append(fixture.nativeElement as HTMLElement);
  await settle(fixture);
  const host = fixture.componentInstance;
  const editor = host.editor();
  const paragraphId = editor.surface!.session.paragraphIds()[caretIndex]!;
  editor.surface!.setSelection({
    anchor: { paragraphId, offset: 3 },
    head: { paragraphId, offset: 3 },
  });
  return { fixture, host, editor };
}

interface SavedBox {
  readonly cx: number;
  readonly cy: number;
  readonly autofit: 'spAutoFit' | 'noAutofit' | null;
  readonly text: string;
}

/** The size, the autofit setting, and the text of the first text box in the saved document. */
async function savedBox(editor: DocxEditorInstance): Promise<SavedBox | null> {
  const files = unzipSync(new Uint8Array(await editor.save()));
  const xml = strFromU8(files['word/document.xml']!);
  const extent = xml.match(/<wp:extent cx="(\d+)" cy="(\d+)"\/>/);
  if (!extent) return null;
  const autofit = xml.match(/<a:(spAutoFit|noAutofit)\/>/)?.[1] as SavedBox['autofit'];
  const story = xml.match(/<w:txbxContent>[\s\S]*?<\/w:txbxContent>/)?.[0] ?? '';
  return {
    cx: Number(extent[1]),
    cy: Number(extent[2]),
    autofit: autofit ?? null,
    text: (story.match(/<w:t(?: [^>]*)?>[^<]*<\/w:t>/g) ?? [])
      .map((t) => t.replace(/<[^>]+>/g, ''))
      .join('|'),
  };
}

/** The laid-out frame of the first text box, in points, on the page that holds it. */
function laidOutBox(editor: DocxEditorInstance) {
  const pages = editor.surface!.layout().pages;
  for (const [pageIndex, page] of pages.entries()) {
    const record = page.anchoredDrawings?.[0];
    if (!record) continue;
    return {
      pageIndex,
      width: record.width,
      height: record.height,
      top: record.y + page.contentBox.y - page.box.y,
      pageHeight: page.box.height,
    };
  }
  return null;
}

async function insertedBox(block: DocxTextBlock): Promise<SavedBox> {
  const view = await mount();
  expect(view.host.packaged().insertTextBlock(block, 'textbox')).toEqual({ ok: true });
  const box = await savedBox(view.editor);
  if (!box) throw new Error('no text box in the document');
  return box;
}

describe('text block text box fit', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('a short block gives a narrow box that fits its text', async () => {
    const view = await mount();
    expect(view.host.packaged().insertTextBlock(SHORT, 'textbox')).toEqual({ ok: true });
    expect(view.editor.getActiveScope().kind).toBe('frame');
    const box = (await savedBox(view.editor))!;
    expect(box.autofit).toBe('spAutoFit');
    expect(box.text).toBe('Nome:');
    // The text plus the 7.2 pt left and right insets, well under half the page.
    expect(box.cx).toBeGreaterThan(14.4 * EMU_PER_POINT);
    expect(box.cx).toBeLessThan(HALF_PAGE_EMU / 2);
    // One line plus the 3.6 pt top and bottom insets, under the 90 pt default.
    expect(box.cy).toBeGreaterThan(7.2 * EMU_PER_POINT);
    expect(box.cy).toBeLessThan(DEFAULT_HEIGHT_EMU / 2);
    // The laid-out box has the saved size.
    const laid = laidOutBox(view.editor)!;
    expect(Math.round(laid.width * EMU_PER_POINT)).toBe(box.cx);
  });

  test('a long block wraps at half the page width and holds all its lines', async () => {
    const short = await insertedBox(SHORT);
    document.body.replaceChildren();
    const long = await insertedBox(LONG);
    expect(long.cx).toBe(HALF_PAGE_EMU);
    expect(long.autofit).toBe('spAutoFit');
    // Several lines: more than twice the height of the one-line box.
    expect(long.cy).toBeGreaterThan(short.cy * 2);
  });

  test('the widest paragraph sets the width', async () => {
    const wide = await insertedBox(WIDE);
    document.body.replaceChildren();
    const two = await insertedBox(TWO_PARAGRAPHS);
    expect(two.cx).toBe(wide.cx);
    expect(two.cy).toBeGreaterThan(wide.cy);
    expect(two.text).toBe('Nome:|Data de nascimento:');
  });

  test('typing keeps the width and grows the height', async () => {
    const view = await mount();
    expect(view.host.packaged().insertTextBlock(SHORT, 'textbox')).toEqual({ ok: true });
    await settle(view.fixture);
    const before = laidOutBox(view.editor)!;
    const saved = (await savedBox(view.editor))!;
    view.editor.exec({ type: 'insertText', text: ' Maria da Silva Santos de Oliveira' });
    await settle(view.fixture);
    const after = laidOutBox(view.editor)!;
    expect(after.width).toBe(before.width);
    expect(after.height).toBeGreaterThan(before.height);
    expect((await savedBox(view.editor))!.cx).toBe(saved.cx);
  });

  test('a tall box near the page bottom stays on the page', async () => {
    const lines = Array.from({ length: 80 }, (_, index) => paragraph(`Line ${index}`)).join('');
    const probe = await mount(docx(lines));
    const first = probe.editor.surface!.layout().pages[0]!;
    const onFirst = first.fragments.filter((fragment) => fragment.kind === 'paragraph');
    const nearBottom = probe.editor
      .surface!.session.paragraphIds()
      .indexOf((onFirst[onFirst.length - 2] as { paragraphId: string }).paragraphId);
    document.body.replaceChildren();
    const view = await mount(docx(lines), nearBottom);
    const tall: DocxTextBlock = {
      id: 'tall',
      name: 'Campos',
      text: Array.from({ length: 10 }, (_, index) => `Campo ${index}`).join('\n'),
    };
    expect(view.host.packaged().insertTextBlock(tall, 'textbox')).toEqual({ ok: true });
    await settle(view.fixture);
    const laid = laidOutBox(view.editor)!;
    expect(laid.pageIndex).toBe(0);
    expect(laid.top).toBeGreaterThanOrEqual(0);
    expect(laid.top + laid.height).toBeLessThanOrEqual(laid.pageHeight + 0.01);
  });

  test('a block without content keeps the default size', async () => {
    const box = await insertedBox({ id: 'empty', name: 'Vazio', text: '' });
    expect(box.autofit).toBe('noAutofit');
    expect(box.cx).toBe(DEFAULT_WIDTH_EMU);
    expect(box.cy).toBe(DEFAULT_HEIGHT_EMU);
  });

  test('the toolbar text box without fit keeps its fixed size', async () => {
    const view = await mount();
    expect(view.editor.exec({ type: 'insertTextBox' }).ok).toBe(true);
    view.editor.exec({ type: 'insertText', text: 'Nome:' });
    const box = (await savedBox(view.editor))!;
    expect(box.autofit).toBe('noAutofit');
    expect(box.cx).toBe(DEFAULT_WIDTH_EMU);
    expect(box.cy).toBe(DEFAULT_HEIGHT_EMU);
  });

  test('fitTextBoxToText is refused outside a text box', async () => {
    const view = await mount();
    expect(view.editor.can({ type: 'fitTextBoxToText' }).ok).toBe(false);
    expect(view.editor.exec({ type: 'fitTextBoxToText' }).ok).toBe(false);
  });

  test('a refused fit keeps the text at the starting size', async () => {
    const view = await mount();
    const exec = view.editor.exec.bind(view.editor);
    view.editor.exec = ((command) =>
      command.type === 'fitTextBoxToText'
        ? { ok: false, code: 'unsupported', reason: 'refused by the spec' }
        : exec(command)) as typeof view.editor.exec;
    expect(view.host.packaged().insertTextBlock(SHORT, 'textbox')).toEqual({ ok: true });
    const box = (await savedBox(view.editor))!;
    expect(box.text).toBe('Nome:');
    expect(box.cx).toBe(HALF_PAGE_EMU);
    expect(box.cy).toBe(DEFAULT_HEIGHT_EMU);
  });

  test('text box mode is five undo steps: box, text, fit, fill, outline', async () => {
    const view = await mount();
    expect(view.host.packaged().insertTextBlock(SHORT, 'textbox')).toEqual({ ok: true });
    const fitted = (await savedBox(view.editor))!;
    // The outline and the fill.
    view.editor.exec({ type: 'undo' });
    view.editor.exec({ type: 'undo' });
    expect((await savedBox(view.editor))!.cx).toBe(fitted.cx);
    // The fit.
    view.editor.exec({ type: 'undo' });
    const unfitted = (await savedBox(view.editor))!;
    expect(unfitted.cx).toBe(HALF_PAGE_EMU);
    expect(unfitted.text).toBe('Nome:');
    // The text, then the box.
    view.editor.exec({ type: 'undo' });
    expect((await savedBox(view.editor))!.text).toBe('');
    view.editor.exec({ type: 'undo' });
    expect(await savedBox(view.editor)).toBeNull();
  });
});
