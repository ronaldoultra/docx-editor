// In design view a floating text box stays where it is on its page (`report-template-designer`):
// it takes a position from the page, and it anchors above the first list band of the page, so
// a list that grows in a fill does not push it down or to a later page.
import { ChangeDetectionStrategy, Component, viewChild } from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import { createTemplateDesigner, type DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { docx } from '../../testing/docx';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorRootDirective } from '../root.directive';
import { DocxEditorViewportComponent } from '../viewport.component';

/** A title, a table whose second row is a `dx:list:items` band, and an empty paragraph. */
const REPORT = docx(
  '<w:p><w:r><w:t>Title</w:t></w:r></w:p>' +
    '<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>' +
    '<w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>Head</w:t></w:r></w:p></w:tc></w:tr>' +
    '<w:sdt><w:sdtPr><w:tag w:val="dx:list:items"/></w:sdtPr><w:sdtContent>' +
    '<w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>row</w:t></w:r></w:p></w:tc></w:tr>' +
    '</w:sdtContent></w:sdt></w:tbl><w:p/>'
);

/** The same report with no paragraph above the table. */
const TABLE_FIRST = docx(
  '<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>' +
    '<w:sdt><w:sdtPr><w:tag w:val="dx:list:items"/></w:sdtPr><w:sdtContent>' +
    '<w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>row</w:t></w:r></w:p></w:tc></w:tr>' +
    '</w:sdtContent></w:sdt></w:tbl><w:p/>'
);

@Component({
  selector: 'spec-template-design-drawing-pin-host',
  imports: [DocxEditorRootDirective, DocxEditorViewportComponent, DocxEditorContentComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes">
    <docx-editor-viewport>
      <docx-editor-content />
    </docx-editor-viewport>
  </ng-container>`,
})
class PinHost {
  bytes = REPORT;
  readonly root = viewChild.required(DocxEditorRootDirective);
  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

async function mount(bytes = REPORT): Promise<{
  fixture: ComponentFixture<PinHost>;
  editor: DocxEditorInstance;
}> {
  const fixture = TestBed.createComponent(PinHost);
  fixture.componentInstance.bytes = bytes;
  await settle(fixture);
  document.body.append(fixture.nativeElement as HTMLElement);
  await settle(fixture);
  return { fixture, editor: fixture.componentInstance.editor() };
}

interface TreeNode {
  readonly id: string;
  readonly kind: string;
  readonly localName?: string;
  readonly attributes?: readonly { readonly localName: string; readonly value: string }[];
  readonly children?: readonly TreeNode[];
}

/** Each drawing in the body: its id, its paragraph, and its vertical and horizontal frames. */
function drawings(editor: DocxEditorInstance) {
  const found: { id: string; paragraphId: string; frameV?: string; frameH?: string }[] = [];
  const frame = (node: TreeNode, name: string): string | undefined => {
    if (node.localName === name)
      return node.attributes?.find((a) => a.localName === 'relativeFrom')?.value;
    for (const child of node.children ?? []) {
      const value = frame(child, name);
      if (value !== undefined) return value;
    }
    return undefined;
  };
  const walk = (node: TreeNode, paragraphId: string | null): void => {
    const here = node.kind === 'paragraph' ? node.id : paragraphId;
    if (node.kind === 'drawing' && here) {
      found.push({
        id: node.id,
        paragraphId: here,
        frameV: frame(node, 'positionV'),
        frameH: frame(node, 'positionH'),
      });
      return;
    }
    for (const child of node.children ?? []) walk(child, here);
  };
  walk(editor.surface!.session.part().root as unknown as TreeNode, null);
  return found;
}

/** Put the caret in the empty paragraph after the table. */
function caretAfterTable(editor: DocxEditorInstance): string {
  const ids = editor.surface!.session.paragraphIds();
  const last = ids[ids.length - 1]!;
  editor.surface!.setSelection({
    anchor: { paragraphId: last, offset: 0 },
    head: { paragraphId: last, offset: 0 },
  });
  return last;
}

describe('template design view pins floating text boxes', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('without design view, a new box keeps the Word frames at the caret paragraph', async () => {
    const { editor } = await mount();
    const last = caretAfterTable(editor);
    expect(editor.exec({ type: 'insertTextBox' }).ok).toBe(true);
    const [box] = drawings(editor);
    expect(box).toMatchObject({ paragraphId: last, frameV: 'paragraph', frameH: 'column' });
  });

  test('in design view, a new box takes page frames and anchors above the list band', async () => {
    const { fixture, editor } = await mount();
    (await createTemplateDesigner(editor)).setDesignView(true);
    await settle(fixture);
    const title = editor.surface!.session.paragraphIds()[0]!;
    caretAfterTable(editor);
    expect(editor.exec({ type: 'insertTextBox' }).ok).toBe(true);
    const [box] = drawings(editor);
    expect(box).toMatchObject({ paragraphId: title, frameV: 'page', frameH: 'page' });
  });

  test('in design view, moving a paragraph-relative box pins it to the page', async () => {
    const { fixture, editor } = await mount();
    const last = caretAfterTable(editor);
    expect(editor.exec({ type: 'insertTextBox' }).ok).toBe(true);
    editor.surface!.setActiveScope({ kind: 'body' });
    (await createTemplateDesigner(editor)).setDesignView(true);
    await settle(fixture, 2);
    const [box] = drawings(editor);
    expect(editor.surface!.selectDrawing(box!.id, last)).toBe(true);
    const moved = editor.exec({ type: 'setImagePosition', verticalEmu: -12_700 * 40 });
    expect(moved?.ok ?? true).toBe(true);
    await settle(fixture, 2);
    const title = editor.surface!.session.paragraphIds()[0]!;
    const [after] = drawings(editor);
    expect(after).toMatchObject({ paragraphId: title, frameV: 'page', frameH: 'page' });
  });

  test('with no paragraph above the band, the box keeps its anchor but takes page frames', async () => {
    const { fixture, editor } = await mount(TABLE_FIRST);
    (await createTemplateDesigner(editor)).setDesignView(true);
    await settle(fixture);
    const last = caretAfterTable(editor);
    expect(editor.exec({ type: 'insertTextBox' }).ok).toBe(true);
    const [box] = drawings(editor);
    expect(box).toMatchObject({ paragraphId: last, frameV: 'page', frameH: 'page' });
  });
});
