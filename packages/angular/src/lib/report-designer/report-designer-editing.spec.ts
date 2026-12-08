// `<docx-report-designer>` has the editing features of `<docx-editor>`
// (`angular-report-designer`: "Same editing features as the text editor").
import { ChangeDetectionStrategy, Component, viewChild } from '@angular/core';
import type { ComponentFixture } from '@angular/core/testing';
import { By } from '@angular/platform-browser';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test, vi } from 'vitest';
import { contextMenuSlots, rightClick, scrollerOf } from '../../testing/context-menu';
import { docx } from '../../testing/docx';
import { configureZoneless, engineOf, render, settle } from '../../testing/harness';
import { DocxContentControlChrome } from '../content-control/content-control-state';
import { DocxEditorComponent } from '../docx-editor.component';
import { DocxEditorRootDirective } from '../root.directive';
import { DocxReportDesignerComponent } from './report-designer.component';

const field = (tag: string, text: string): string =>
  `<w:p><w:sdt><w:sdtPr><w:tag w:val="${tag}"/><w:text/></w:sdtPr><w:sdtContent>` +
  `<w:r><w:t>${text}</w:t></w:r></w:sdtContent></w:sdt></w:p>`;

const TABLE = docx(
  '<w:p><w:r><w:t>Before</w:t></w:r></w:p>' +
    '<w:tbl><w:tblGrid><w:gridCol w:w="3600"/></w:tblGrid>' +
    `<w:tr><w:tc>${field('dx:field:company', 'Company')}</w:tc></w:tr></w:tbl>`
);

@Component({
  selector: 'spec-report-designer-editing-host',
  imports: [DocxReportDesignerComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-report-designer [template]="bytes" />`,
})
class DesignerHost {
  readonly bytes = TABLE;
}

@Component({
  selector: 'spec-report-designer-editing-editor',
  imports: [DocxEditorComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor [document]="bytes" />`,
})
class EditorHost {
  readonly bytes = TABLE;
  readonly editor = viewChild.required(DocxEditorComponent);
}

/** The design root of a mounted host: the first root in the tree. */
function rootNode(fixture: ComponentFixture<unknown>) {
  return fixture.debugElement.queryAllNodes(By.directive(DocxEditorRootDirective))[0]!;
}

function rootOf(fixture: ComponentFixture<unknown>): DocxEditorRootDirective {
  return rootNode(fixture).injector.get(DocxEditorRootDirective);
}

async function mount<T>(
  component: new () => T
): Promise<{ fixture: ComponentFixture<T>; container: HTMLElement; editor: DocxEditorInstance }> {
  const fixture = await render(component);
  const container = fixture.nativeElement as HTMLElement;
  document.body.append(container);
  for (let round = 0; round < 40 && !rootOf(fixture).context.editor()?.surface; round += 1) {
    await settle(fixture, 1);
  }
  await settle(fixture);
  return { fixture, container, editor: engineOf(rootOf(fixture).context.editor()) };
}

/** Put the caret in paragraph `index`: 1 is the field in the table cell. */
async function caretIn(
  fixture: ComponentFixture<unknown>,
  editor: DocxEditorInstance,
  index: number
): Promise<void> {
  const surface = editor.surface!;
  const paragraphId = surface.session.paragraphIds()[index]!;
  surface.setSelection({ anchor: { paragraphId, offset: 1 }, head: { paragraphId, offset: 1 } });
  await settle(fixture);
}

beforeEach(() => configureZoneless());
afterEach(() => document.body.replaceChildren());

describe('docx-report-designer editing parity', () => {
  test('a table cell has the same context menu rows as in <docx-editor>', async () => {
    const slotsOf = async <T>(component: new () => T) => {
      const { fixture, container, editor } = await mount(component);
      await caretIn(fixture, editor, 1);
      expect(editor.snapshot().table).not.toBeNull();
      await rightClick(scrollerOf(container));
      const slots = contextMenuSlots(container);
      fixture.destroy();
      document.body.replaceChildren();
      return slots;
    };
    const editorSlots = await slotsOf(EditorHost);
    const designerSlots = await slotsOf(DesignerHost);
    expect(editorSlots).toContain('table.insertRowBelow');
    expect(designerSlots).toEqual(editorSlots);
  });

  test('a footer opens with the header and footer chrome, and takes a page number field', async () => {
    const { fixture, container, editor } = await mount(DesignerHost);
    expect(editor.exec({ type: 'editHeaderFooter', position: 'footer' }).ok).toBe(true);
    await settle(fixture);
    const bar = container.querySelector<HTMLElement>('[data-testid="docx-hf-chrome"]')!;
    expect(bar.textContent).toContain('Footer');

    const options = [...bar.querySelectorAll('button')].find((button) =>
      button.textContent?.includes('Options')
    )!;
    options.click();
    await settle(fixture);
    const pageNumber = [
      ...container.querySelectorAll<HTMLButtonElement>('button[role="menuitem"]'),
    ].find((button) => button.textContent?.includes('Insert current page number'))!;
    const exec = vi.spyOn(editor, 'exec');
    pageNumber.click();
    await settle(fixture);
    expect(exec).toHaveBeenCalledWith({ type: 'insertPageField', field: 'PAGE' });
    expect(exec.mock.results[0]?.value).toMatchObject({ ok: true });
    expect(editor.getHeaderFooterState()?.editing).toBe('footer');
  });

  test('the caret in a field marker gives the packaged content control popup', async () => {
    const { fixture, container, editor } = await mount(DesignerHost);
    await caretIn(fixture, editor, 1);
    const chrome = rootNode(fixture).injector.get(DocxContentControlChrome);
    expect(chrome.control()?.tag).toBe('dx:field:company');
    chrome.openInspector();
    await settle(fixture);
    const panel = container.querySelector<HTMLElement>(
      '[data-testid="content-control-inspector"]'
    )!;
    expect(panel.getAttribute('role')).toBe('dialog');
    expect(
      panel.querySelector('[data-testid="content-control-inspector-tag"]')?.textContent
    ).toContain('dx:field:company');
  });
});
