// Task 6.4: the fill and outline controls of the text-blocks pane. They show only with
// `textBoxStyleControls` in text box mode, start from `textBoxStyle`, set the pane default that
// the next text box takes, and report each change. Every spec runs zoneless.
import { ChangeDetectionStrategy, Component, signal, viewChild } from '@angular/core';
import { TestBed } from '@angular/core/testing';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { strFromU8, unzipSync } from 'fflate';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { docx, paragraph } from '../../testing/docx';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import { DocxEditorComponent } from '../docx-editor.component';
import type { DocxTextBlockBoxStyle } from './text-block-box-style';
import type { DocxTextBlock } from './text-block-insert';
import type { DocxEditorTextBlocksOptions } from './text-blocks.component';

const BYTES = docx(paragraph('Cláusula padrão'));
const FORM: DocxTextBlock = { id: 'b1', name: 'Dados', text: 'Nome:' };

@Component({
  selector: 'spec-text-block-style-controls-host',
  imports: [DocxEditorComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor [document]="bytes" [textBlocks]="textBlocks()" />`,
})
class ControlsHost {
  readonly bytes = BYTES;
  readonly textBlocks = signal<DocxEditorTextBlocksOptions>({ blocks: [FORM] });
  readonly packaged = viewChild.required(DocxEditorComponent);
  editor(): DocxEditorInstance {
    return engineOf(this.packaged().getEditor());
  }
}

async function mount(options: Partial<DocxEditorTextBlocksOptions> = {}) {
  const fixture = TestBed.createComponent(ControlsHost);
  const changes: DocxTextBlockBoxStyle[] = [];
  fixture.componentInstance.textBlocks.set({
    blocks: [FORM],
    defaultOpen: true,
    onTextBoxStyleChange: (style) => changes.push(style),
    ...options,
  });
  const container = fixture.nativeElement as HTMLElement;
  document.body.append(container);
  await settle(fixture);
  const editor = fixture.componentInstance.editor();
  const paragraphId = editor.surface!.session.paragraphIds()[0]!;
  editor.surface!.setSelection({
    anchor: { paragraphId, offset: 3 },
    head: { paragraphId, offset: 3 },
  });
  const control = (name: string) =>
    container.querySelector<HTMLInputElement>(`[data-docx-text-blocks-style="${name}"]`);
  return { fixture, container, editor, changes, control };
}

/** Set an input value as the user does, then let the pane render. */
async function enter(
  view: Awaited<ReturnType<typeof mount>>,
  name: string,
  value: string,
  event: 'input' | 'change'
) {
  const input = view.control(name)!;
  input.value = value;
  input.dispatchEvent(new Event(event));
  await settle(view.fixture);
}

async function click(view: Awaited<ReturnType<typeof mount>>, name: string) {
  view.control(name)!.click();
  await settle(view.fixture);
}

async function boxShape(editor: DocxEditorInstance): Promise<string> {
  const files = unzipSync(new Uint8Array(await editor.save()));
  const xml = strFromU8(files['word/document.xml']!);
  const shape = xml.match(/<wps:spPr>[\s\S]*?<\/wps:spPr>/)?.[0];
  if (!shape) throw new Error('no text box in the document');
  return shape;
}

const NO_FILL = /<\/a:prstGeom><a:noFill\/>/;
const NO_OUTLINE = /<a:ln[^>]*><a:noFill\/>/;

describe('text block box style controls', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('show only with textBoxStyleControls, in text box mode', async () => {
    const hidden = await mount({ defaultInsertMode: 'textbox' });
    expect(hidden.control('fill')).toBeNull();
    document.body.replaceChildren();

    const textMode = await mount({ textBoxStyleControls: true });
    expect(textMode.control('fill')).toBeNull();
    textMode.container
      .querySelector<HTMLButtonElement>('[data-docx-text-blocks-mode="textbox"]')!
      .click();
    await settle(textMode.fixture);
    expect(textMode.control('fill')).not.toBeNull();
    expect(textMode.control('fill')!.checked).toBe(false);
    expect(textMode.control('fillColor')!.disabled).toBe(true);
    expect(textMode.control('outline')!.checked).toBe(false);
    expect(textMode.control('outlineWidth')!.disabled).toBe(true);
    expect(textMode.container.textContent).toContain('Text box style');
  });

  test('start from textBoxStyle', async () => {
    const view = await mount({
      textBoxStyleControls: true,
      defaultInsertMode: 'textbox',
      textBoxStyle: { fill: { color: 'FFF2CC' }, outline: { color: '1F3864', widthPt: 2 } },
    });
    expect(view.control('fill')!.checked).toBe(true);
    expect(view.control('fillColor')!.value).toBe('#fff2cc');
    expect(view.control('outline')!.checked).toBe(true);
    expect(view.control('outlineColor')!.value).toBe('#1f3864');
    expect(view.control('outlineWidth')!.value).toBe('2');
  });

  test('a fill pick styles the next text box and reports the style', async () => {
    const view = await mount({ textBoxStyleControls: true, defaultInsertMode: 'textbox' });
    await click(view, 'fill');
    await enter(view, 'fillColor', '#e2efda', 'input');
    expect(view.changes.at(-1)).toEqual({ fill: { visible: true, color: '#e2efda' } });

    view.container.querySelector<HTMLButtonElement>('[data-docx-text-block-card]')!.click();
    await settle(view.fixture);
    const shape = await boxShape(view.editor);
    expect(shape).toContain('<a:solidFill><a:srgbClr val="E2EFDA"/></a:solidFill>');
    expect(shape).toMatch(NO_OUTLINE);
  });

  test('an outline pick sets color and width, and a switch off removes it', async () => {
    const view = await mount({ textBoxStyleControls: true, defaultInsertMode: 'textbox' });
    await click(view, 'outline');
    await enter(view, 'outlineColor', '#c00000', 'input');
    await enter(view, 'outlineWidth', '3', 'change');
    expect(view.changes.at(-1)).toEqual({
      outline: { visible: true, color: '#c00000', widthPt: 3 },
    });
    expect(view.fixture.componentInstance.packaged().insertTextBlock(FORM, 'textbox')).toEqual({
      ok: true,
    });
    const shape = await boxShape(view.editor);
    expect(shape).toContain('<a:ln w="38100"><a:solidFill><a:srgbClr val="C00000"/>');
    expect(shape).toMatch(NO_FILL);

    await click(view, 'outline');
    expect(view.changes.at(-1)).toEqual({});
    expect(view.control('outlineColor')!.disabled).toBe(true);
  });

  test('a width out of range is clamped', async () => {
    const view = await mount({ textBoxStyleControls: true, defaultInsertMode: 'textbox' });
    await click(view, 'outline');
    await enter(view, 'outlineWidth', '5000', 'change');
    expect(view.changes.at(-1)?.outline?.widthPt).toBe(1584);
    await enter(view, 'outlineWidth', '0', 'change');
    expect(view.changes.at(-1)?.outline?.widthPt).toBe(0.25);
  });
});
