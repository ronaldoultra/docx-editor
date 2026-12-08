// `insertTemplateFieldBox` of the template designer (`report-designer-textbox-fields` task 2.2,
// design D4): a floating text box that holds one field, at a margin position, in one undo
// step, with the refusals of a text box insert and of a field insert.
import { ChangeDetectionStrategy, Component, signal, viewChild } from '@angular/core';
import { TestBed } from '@angular/core/testing';
import type { EditorModule } from '@docx-editor.dev/core';
import {
  createTemplateDesigner,
  type DocxEditorInstance,
  type TemplateDesigner,
} from '@docx-editor.dev/core/editor';
import { strFromU8, unzipSync } from 'fflate';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { docx, headerDocx, paragraph } from '../../testing/docx';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import { DocxEditorComponent, type DocxEditorMode } from '../docx-editor.component';

const PAGE_LEFT = 100;
const PAGE_TOP = 50;
/** A point 77 pt into the first page: inside the first block, past the 72 pt margins. */
const FIRST_BLOCK = { clientX: PAGE_LEFT + (77 * 4) / 3, clientY: PAGE_TOP + (77 * 4) / 3 };
const AT = { ...FIRST_BLOCK, leftPt: 72, topPt: 36 };

const BODY = paragraph('Relatório') + paragraph('Fim');
const TABLE_FIRST = docx(
  '<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>' +
    `<w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr>${paragraph('cell')}</w:tc></w:tr>` +
    '</w:tbl>' +
    paragraph('after')
);
const LIST_FIRST = docx(
  '<w:sdt><w:sdtPr><w:tag w:val="dx:list:items"/></w:sdtPr><w:sdtContent>' +
    paragraph('Item') +
    '</w:sdtContent></w:sdt>' +
    paragraph('Fim')
);

/** A review module: suggesting mode needs one, and an author. */
const REVIEW: EditorModule = {
  id: 'review',
  review: {
    displayModes: ['all-markup', 'proposed', 'original'],
    collectReviewItems: () => [],
    revisionItemsOfParagraph: () => [],
  },
};

@Component({
  selector: 'spec-template-field-box-host',
  imports: [DocxEditorComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor
    [document]="bytes()"
    [mode]="mode()"
    [modules]="modules()"
    [author]="author()"
  />`,
})
class FieldBoxHost {
  readonly bytes = signal<Uint8Array>(docx(BODY));
  readonly mode = signal<DocxEditorMode>('edit');
  readonly modules = signal<readonly EditorModule[] | undefined>(undefined);
  readonly author = signal<string | undefined>(undefined);
  readonly packaged = viewChild.required(DocxEditorComponent);
  editor(): DocxEditorInstance {
    return engineOf(this.packaged().getEditor());
  }
}

async function mount(setup: (host: FieldBoxHost) => void = () => {}) {
  const fixture = TestBed.createComponent(FieldBoxHost);
  setup(fixture.componentInstance);
  const container = fixture.nativeElement as HTMLElement;
  document.body.append(container);
  await settle(fixture);
  const editor = fixture.componentInstance.editor();
  editor.setZoom(1);
  const pages = container.querySelector<HTMLElement>('.docx-pages');
  if (pages) pages.getBoundingClientRect = () => new DOMRect(PAGE_LEFT, PAGE_TOP, 1000, 2000);
  await settle(fixture, 2);
  const designer: TemplateDesigner = await createTemplateDesigner(editor);
  return { fixture, editor, designer };
}

async function documentXml(editor: DocxEditorInstance): Promise<string> {
  const files = unzipSync(new Uint8Array(await editor.save()));
  return strFromU8(files['word/document.xml']!);
}

/** The laid-out floating boxes, in points from the page corner. */
function laidOutBoxes(editor: DocxEditorInstance) {
  return editor.surface!.layout().pages.flatMap((page) =>
    (page.anchoredDrawings ?? []).map((drawing) => ({
      left: drawing.x + page.contentBox.x - page.box.x,
      top: drawing.y + page.contentBox.y - page.box.y,
      marginLeft: page.contentBox.x - page.box.x,
      marginTop: page.contentBox.y - page.box.y,
    }))
  );
}

/** Expect a refusal with `code` that changes neither the document nor the selection. */
async function expectRefused(
  view: Awaited<ReturnType<typeof mount>>,
  path: string,
  code: string
): Promise<void> {
  const before = await documentXml(view.editor);
  const selection = view.editor.query({ type: 'selection' });
  const scope = view.editor.surface!.activeScope();
  expect(view.designer.insertTemplateFieldBox(path, AT)).toMatchObject({ ok: false, code });
  await settle(view.fixture, 2);
  expect(await documentXml(view.editor)).toBe(before);
  expect(view.editor.query({ type: 'selection' })).toEqual(selection);
  expect(view.editor.surface!.activeScope()).toEqual(scope);
}

describe('insertTemplateFieldBox', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('puts a box with the field at the margin position, and one undo removes it', async () => {
    const view = await mount();
    const before = await documentXml(view.editor);

    expect(view.designer.insertTemplateFieldBox('company', AT)).toEqual({
      ok: true,
      changed: true,
      path: 'company',
    });
    await settle(view.fixture, 2);

    const xml = await documentXml(view.editor);
    expect(xml).toContain('<w:tag w:val="dx:field:company"/>');
    expect(xml).toContain('<a:spAutoFit/>');
    expect(xml).toContain('<wp:positionH relativeFrom="margin">');
    const [box] = laidOutBoxes(view.editor);
    expect(box!.left).toBeCloseTo(box!.marginLeft + 72, 3);
    expect(box!.top).toBeCloseTo(box!.marginTop + 36, 3);

    // The caret is after the field, in the box.
    const [entry] = view.designer.templateMarkers();
    expect(entry?.path).toBe('company');
    const head = view.editor.surface!.state().selection.head;
    expect(head).toEqual(entry!.selection!.head);
    expect(view.editor.surface!.activeScope().kind).toBe('frame');

    expect(view.editor.exec({ type: 'undo' }).ok).toBe(true);
    await settle(view.fixture, 2);
    expect(await documentXml(view.editor)).toBe(before);
    expect(laidOutBoxes(view.editor)).toHaveLength(0);
  });

  test('a box anchored in a list prototype writes the path in the list scope', async () => {
    const view = await mount((host) => host.bytes.set(LIST_FIRST));
    expect(view.designer.insertTemplateFieldBox('items[].sku', AT)).toEqual({
      ok: true,
      changed: true,
      path: 'sku',
    });
    expect(await documentXml(view.editor)).toContain('<w:tag w:val="dx:field:sku"/>');
  });

  test('a list item field outside every list is refused with out-of-scope', async () => {
    await expectRefused(await mount(), 'items[].sku', 'out-of-scope');
  });

  test('a table cell is refused with the text box code', async () => {
    const view = await mount((host) => host.bytes.set(TABLE_FIRST));
    await expectRefused(view, 'company', 'unsupported');
  });

  test('a header story is refused with the text box code', async () => {
    const view = await mount((host) => host.bytes.set(headerDocx()));
    expect(view.editor.exec({ type: 'editHeaderFooter', position: 'header' }).ok).toBe(true);
    await settle(view.fixture, 2);
    await expectRefused(view, 'company', 'unsupported');
  });

  test('suggesting mode is refused with the text box code', async () => {
    const view = await mount((host) => {
      host.modules.set([REVIEW]);
      host.author.set('Ada');
      host.mode.set('suggesting');
    });
    expect(view.editor.getEditingMode()).toBe('suggesting');
    await expectRefused(view, 'company', 'unsupported');
  });
});
