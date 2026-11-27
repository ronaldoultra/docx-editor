// Task 6.5: the fill and outline of the text box that `'textbox'` mode inserts. The pane default
// (`textBoxStyle`), the block style over it, no style, a fill alone, invalid values skipped, and
// `'text'` mode that ignores the style. Every spec runs zoneless.
import { ChangeDetectionStrategy, Component, signal, viewChild } from '@angular/core';
import { TestBed } from '@angular/core/testing';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { strFromU8, unzipSync } from 'fflate';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { docx, paragraph } from '../../testing/docx';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import { DocxEditorComponent } from '../docx-editor.component';
import type { DocxTextBlockBoxStyle } from './text-block-box-style';
import type { DocxTextBlock, DocxTextBlockInsertEvent } from './text-block-insert';
import type { DocxEditorTextBlocksOptions } from './text-blocks.component';

const BYTES = docx(paragraph('Cláusula padrão') + paragraph('Second paragraph'));
const FORM: DocxTextBlock = { id: 'b1', name: 'Dados do cliente', text: 'Nome:\nCPF:' };
const PANE_STYLE: DocxTextBlockBoxStyle = {
  fill: { color: 'FFF2CC' },
  outline: { color: '#1F3864', widthPt: 2, dash: 'dash' },
};

@Component({
  selector: 'spec-text-block-box-style-host',
  imports: [DocxEditorComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor
    [document]="bytes"
    [textBlocks]="textBlocks()"
    (textBlockInsert)="events.push($event)"
  />`,
})
class StyleHost {
  readonly bytes = BYTES;
  readonly textBlocks = signal<DocxEditorTextBlocksOptions>({ blocks: [FORM] });
  readonly events: DocxTextBlockInsertEvent[] = [];
  readonly packaged = viewChild.required(DocxEditorComponent);
  editor(): DocxEditorInstance {
    return engineOf(this.packaged().getEditor());
  }
}

async function mount(options: Partial<DocxEditorTextBlocksOptions> = {}) {
  const fixture = TestBed.createComponent(StyleHost);
  fixture.componentInstance.textBlocks.set({ blocks: [FORM], ...options });
  const container = fixture.nativeElement as HTMLElement;
  document.body.append(container);
  await settle(fixture);
  const host = fixture.componentInstance;
  const editor = host.editor();
  const paragraphId = editor.surface!.session.paragraphIds()[0]!;
  editor.surface!.setSelection({
    anchor: { paragraphId, offset: 3 },
    head: { paragraphId, offset: 3 },
  });
  return { fixture, host, container, editor };
}

async function documentXml(editor: DocxEditorInstance): Promise<string> {
  const files = unzipSync(new Uint8Array(await editor.save()));
  return strFromU8(files['word/document.xml']!);
}

/** The shape properties of the first text box in the saved document. */
/** The box has no fill: `a:noFill` right after the geometry. */
const NO_FILL = /<\/a:prstGeom><a:noFill\/>/;
/** The box has no outline: `a:noFill` inside `a:ln`. */
const NO_OUTLINE = /<a:ln[^>]*><a:noFill\/>/;

async function boxShape(editor: DocxEditorInstance): Promise<string> {
  const xml = await documentXml(editor);
  const shape = xml.match(/<wps:spPr>[\s\S]*?<\/wps:spPr>/)?.[0];
  if (!shape) throw new Error('no text box in the document');
  return shape;
}

/** The text of each paragraph inside the text boxes of the saved document. */
async function boxText(editor: DocxEditorInstance): Promise<string[]> {
  const xml = await documentXml(editor);
  const boxes = xml.match(/<w:txbxContent[\s\S]*?<\/w:txbxContent>/g) ?? [];
  return boxes.flatMap((box) =>
    (box.match(/<w:p[ >][\s\S]*?<\/w:p>/g) ?? []).map((p) =>
      (p.match(/<w:t(?: [^>]*)?>([^<]*)<\/w:t>/g) ?? [])
        .map((t) => t.replace(/<[^>]+>/g, ''))
        .join('')
    )
  );
}

describe('text block box style', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('the pane default styles the box and the caret goes back into it', async () => {
    const view = await mount({ textBoxStyle: PANE_STYLE });
    expect(view.host.packaged().insertTextBlock(FORM, 'textbox')).toEqual({ ok: true });
    await settle(view.fixture);
    expect(view.editor.getActiveScope().kind).toBe('frame');
    expect(view.editor.getSelectedImage()).toBeNull();
    const shape = await boxShape(view.editor);
    expect(shape).toContain('<a:solidFill><a:srgbClr val="FFF2CC"/></a:solidFill>');
    expect(shape).toContain('<a:ln w="25400"><a:solidFill><a:srgbClr val="1F3864"/>');
    expect(shape).toContain('<a:prstDash val="dash"/>');
    expect(await boxText(view.editor)).toEqual(['Nome:', 'CPF:']);
  });

  test('typing after the insertion lands in the box', async () => {
    const view = await mount({ textBoxStyle: PANE_STYLE });
    view.host.packaged().insertTextBlock(FORM, 'textbox');
    expect(view.editor.exec({ type: 'insertText', text: ' 1' }).ok).toBe(true);
    expect(await boxText(view.editor)).toEqual(['Nome:', 'CPF: 1']);
  });

  test('the block style is over the pane default, field by field', async () => {
    const view = await mount({ textBoxStyle: PANE_STYLE });
    const block: DocxTextBlock = {
      ...FORM,
      boxStyle: { fill: { color: { theme: 'accent1', shift: 40 } }, outline: { widthPt: 4 } },
    };
    expect(view.host.packaged().insertTextBlock(block, 'textbox')).toEqual({ ok: true });
    const shape = await boxShape(view.editor);
    // The fixture has no theme part, so the engine writes the RRGGBB of the default theme.
    expect(shape).toContain('<a:solidFill><a:srgbClr val="8FAADC"/></a:solidFill>');
    expect(shape).not.toContain('FFF2CC');
    // The width comes from the block; the color and the dash from the pane.
    expect(shape).toContain('<a:ln w="50800"><a:solidFill><a:srgbClr val="1F3864"/>');
    expect(shape).toContain('<a:prstDash val="dash"/>');
  });

  test('no style gives a transparent box without an outline', async () => {
    const view = await mount();
    expect(view.host.packaged().insertTextBlock(FORM, 'textbox')).toEqual({ ok: true });
    expect(view.editor.getActiveScope().kind).toBe('frame');
    const shape = await boxShape(view.editor);
    expect(shape).toMatch(NO_FILL);
    expect(shape).toMatch(NO_OUTLINE);
    // The box, the text, the fit, the fill, and the outline: five undo steps remove all.
    for (let step = 0; step < 5; step += 1) view.editor.exec({ type: 'undo' });
    expect(await documentXml(view.editor)).not.toContain('<wps:spPr>');
  });

  test('a fill without an outline has no outline', async () => {
    const view = await mount();
    const block: DocxTextBlock = {
      ...FORM,
      boxStyle: { fill: { color: 'E2EFDA', transparency: 0.5 } },
    };
    expect(view.host.packaged().insertTextBlock(block, 'textbox')).toEqual({ ok: true });
    const shape = await boxShape(view.editor);
    expect(shape).toContain('<a:srgbClr val="E2EFDA"><a:alpha val="50000"/></a:srgbClr>');
    expect(shape).toMatch(NO_OUTLINE);
    // The outline is the last undo step: one undo gives it back and keeps the fill and the text.
    view.editor.exec({ type: 'undo' });
    const undone = await boxShape(view.editor);
    expect(undone).not.toMatch(NO_OUTLINE);
    expect(undone).toContain('E2EFDA');
    expect(await boxText(view.editor)).toEqual(['Nome:', 'CPF:']);
  });

  test('a hidden fill and outline remove both', async () => {
    const view = await mount({
      textBoxStyle: { fill: { visible: false, color: 'FF0000' }, outline: { visible: false } },
    });
    expect(view.host.packaged().insertTextBlock(FORM, 'textbox')).toEqual({ ok: true });
    const shape = await boxShape(view.editor);
    expect(shape).toMatch(NO_FILL);
    expect(shape).toMatch(NO_OUTLINE);
    expect(shape).not.toContain('FF0000');
  });

  test('an invalid value is skipped and never refuses the text', async () => {
    const view = await mount();
    const block = {
      ...FORM,
      boxStyle: {
        fill: { color: 'red', transparency: 2 },
        outline: { color: '00B050', widthPt: 0.1, dash: 'zigzag' },
      },
    } as unknown as DocxTextBlock;
    expect(view.host.packaged().insertTextBlock(block, 'textbox')).toEqual({ ok: true });
    const shape = await boxShape(view.editor);
    // The fill has no valid value, so the box stays transparent.
    expect(shape).toMatch(NO_FILL);
    expect(shape).toContain('<a:ln w="12700"><a:solidFill><a:srgbClr val="00B050"/>');
    expect(shape).not.toContain('zigzag');
    expect(await boxText(view.editor)).toEqual(['Nome:', 'CPF:']);
  });

  test("'text' mode ignores the style", async () => {
    const view = await mount({ textBoxStyle: PANE_STYLE });
    const block: DocxTextBlock = { ...FORM, boxStyle: PANE_STYLE };
    expect(view.host.packaged().insertTextBlock(block)).toEqual({ ok: true });
    const xml = await documentXml(view.editor);
    expect(xml).not.toContain('<wps:spPr>');
    expect(xml).not.toContain('FFF2CC');
  });

  test('a card click in text box mode uses the pane default', async () => {
    const view = await mount({ textBoxStyle: PANE_STYLE, defaultInsertMode: 'textbox' });
    view.container.querySelector<HTMLButtonElement>('[data-docx-text-blocks-toggle]')?.click();
    await settle(view.fixture);
    view.container.querySelector<HTMLButtonElement>('[data-docx-text-block-card]')!.click();
    await settle(view.fixture);
    expect(view.host.events).toEqual([{ block: FORM, mode: 'textbox', result: { ok: true } }]);
    expect(await boxShape(view.editor)).toContain('<a:srgbClr val="FFF2CC"/>');
  });
});
