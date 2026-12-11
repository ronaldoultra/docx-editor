// The design view chrome of the report template designer (`report-template-designer` §4):
// a kind and path label on each `dx:` control, painted as furniture the selection skips.
import { ChangeDetectionStrategy, Component, viewChild } from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import {
  createTemplateDesigner,
  runChromeExport,
  type DocxEditorInstance,
} from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { docx } from '../../testing/docx';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorRootDirective } from '../root.directive';
import { DocxEditorViewportComponent } from '../viewport.component';

/** A fixture of the core template tests. `node:fs` loads at run time, where specs run in Node. */
async function readFixture(name: string): Promise<Uint8Array> {
  const fs = (await import(/* @vite-ignore */ ['node', 'fs'].join(':'))) as {
    readFileSync(path: string): Uint8Array;
  };
  const cwd = (globalThis as unknown as { process: { cwd(): string } }).process.cwd();
  const base = cwd.replaceAll('\\', '/').replace(/\/packages\/angular\/?$/, '');
  return new Uint8Array(
    fs.readFileSync(`${base}/packages/core/src/template/__tests__/fixtures/${name}`)
  );
}

const SALES = await readFixture('template-sales-by-date.docx');

/** One table whose 80 rows are one `dx:list:items` band, long enough to break across pages. */
const LONG_BAND = docx(
  '<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>' +
    '<w:sdt><w:sdtPr><w:tag w:val="dx:list:items"/></w:sdtPr><w:sdtContent>' +
    Array.from(
      { length: 80 },
      (_unused, index) =>
        `<w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>line ${index}</w:t></w:r></w:p></w:tc></w:tr>`
    ).join('') +
    '</w:sdtContent></w:sdt></w:tbl><w:p/>'
);

@Component({
  selector: 'spec-template-design-view-host',
  imports: [DocxEditorRootDirective, DocxEditorViewportComponent, DocxEditorContentComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes">
    <docx-editor-viewport>
      <docx-editor-content />
    </docx-editor-viewport>
  </ng-container>`,
})
class DesignViewHost {
  bytes = SALES;
  readonly root = viewChild.required(DocxEditorRootDirective);
  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

async function mount(bytes = SALES): Promise<{
  fixture: ComponentFixture<DesignViewHost>;
  container: HTMLElement;
  editor: DocxEditorInstance;
}> {
  const fixture = TestBed.createComponent(DesignViewHost);
  fixture.componentInstance.bytes = bytes;
  await settle(fixture);
  const container = fixture.nativeElement as HTMLElement;
  document.body.append(container);
  await settle(fixture);
  return { fixture, container, editor: fixture.componentInstance.editor() };
}

function labels(container: HTMLElement): HTMLElement[] {
  return [...container.querySelectorAll<HTMLElement>('.docx-template-marker-label')];
}

describe('template design view', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('each dx: control shows its kind and path as a label that is not selectable', async () => {
    const { fixture, container, editor } = await mount();
    expect(labels(container)).toEqual([]);

    const designer = await createTemplateDesigner(editor);
    expect(designer.setDesignView(true)).toBe(true);
    await settle(fixture);

    const texts = labels(container).map((label) => label.textContent);
    expect(texts).toContain('list dias');
    expect(texts).toContain('list vendas');
    expect(texts).toContain('list produtos');
    // A field has no label: its box holds its data path.
    expect(texts).not.toContain('field CODIGO');

    const label = labels(container).find((candidate) => candidate.textContent === 'list dias')!;
    expect(label.dataset['templateKind']).toBe('list');
    // Furniture: outside the editable text, marked as the selection mapping's exclusion, and
    // hidden from assistive technology.
    expect(label.getAttribute('contenteditable')).toBe('false');
    expect(label.hasAttribute('data-docx-marker')).toBe(true);
    expect(label.getAttribute('aria-hidden')).toBe('true');
    expect(label.closest('[data-paragraph-id]')).toBeNull();
    expect(label.closest('[data-docx-content-control]')?.getAttribute('contenteditable')).toBe(
      'false'
    );
    // The label is no part of the text the document holds.
    expect(editor.surface!.session.bodyText()).not.toContain('list dias');
  });

  test('the sales template shows three nested band brackets for dias, vendas, and produtos', async () => {
    const { fixture, container, editor } = await mount();
    const designer = await createTemplateDesigner(editor);
    designer.setDesignView(true);
    await settle(fixture);

    const tagOf = (bracket: HTMLElement): string | null =>
      container
        .querySelector(
          `.docx-content-control-chrome[data-docx-content-control="${bracket.dataset['docxContentControl']}"]`
        )
        ?.getAttribute('data-tag') ?? null;
    const brackets = [
      ...container.querySelectorAll<HTMLElement>('.docx-template-band-bracket'),
    ].map((bracket) => ({
      tag: tagOf(bracket),
      depth: bracket.dataset['templateDepth'],
      left: parseFloat(bracket.style.left),
      top: parseFloat(bracket.style.top),
      bottom: parseFloat(bracket.style.top) + parseFloat(bracket.style.height),
      element: bracket,
    }));
    const band = (tag: string) => brackets.find((bracket) => bracket.tag === tag)!;
    const dias = band('dx:list:dias');
    const vendas = band('dx:list:vendas');
    const produtos = band('dx:list:produtos');
    expect([dias.depth, vendas.depth, produtos.depth]).toEqual(['0', '1', '2']);
    // Nested: each inner band is inside its outer band, and closer to the text.
    expect(vendas.top).toBeGreaterThanOrEqual(dias.top);
    expect(vendas.bottom).toBeLessThanOrEqual(dias.bottom);
    expect(produtos.top).toBeGreaterThanOrEqual(vendas.top);
    expect(produtos.bottom).toBeLessThanOrEqual(vendas.bottom);
    expect(dias.left).toBeLessThan(vendas.left);
    expect(vendas.left).toBeLessThan(produtos.left);
    // Furniture, like the labels.
    expect(dias.element.getAttribute('contenteditable')).toBe('false');
    expect(dias.element.hasAttribute('data-docx-marker')).toBe(true);
    expect(dias.element.closest('[data-paragraph-id]')).toBeNull();
  });

  test('a row band labels its bracket in the margin, and a field has no label', async () => {
    const { fixture, container, editor } = await mount();
    const designer = await createTemplateDesigner(editor);
    designer.setDesignView(true);
    await settle(fixture);

    const dias = labels(container).find((label) => label.textContent === 'list dias')!;
    expect(dias.dataset['templatePlacement']).toBe('margin');
    // Not in a chrome layer, so the caret rule that hides field labels does not hide it.
    expect(dias.closest('.docx-content-control-chrome')).toBeNull();
    const bracket = container.querySelector<HTMLElement>(
      `.docx-template-band-bracket[data-docx-content-control="${dias.dataset['docxContentControl']}"]`
    )!;
    const sheetWidth = parseFloat(dias.style.right) + parseFloat(dias.style.maxWidth);
    // The label ends to the left of its bracket.
    expect(sheetWidth - parseFloat(dias.style.right)).toBeLessThan(parseFloat(bracket.style.left));

    // Two bands that start together stack their labels, so neither covers the other.
    const marginTops = labels(container)
      .filter((label) => label.dataset['templatePlacement'] === 'margin')
      .map((label) => parseFloat(label.style.top));
    expect(new Set(marginTops).size).toBe(marginTops.length);

    const fieldLayers = [
      ...container.querySelectorAll<HTMLElement>(
        '.docx-content-control-chrome[data-template-kind="field"]'
      ),
    ];
    expect(fieldLayers.length).toBeGreaterThan(0);
    for (const layer of fieldLayers) {
      expect(layer.querySelector('.docx-template-marker-label')).toBeNull();
    }
  });

  test('a band that breaks across pages has one bracket on each page', async () => {
    const { fixture, container, editor } = await mount(LONG_BAND);
    const designer = await createTemplateDesigner(editor);
    designer.setDesignView(true);
    await settle(fixture);

    const pages = editor.surface!.layout().pages.length;
    expect(pages).toBeGreaterThan(1);
    const brackets = [...container.querySelectorAll<HTMLElement>('.docx-template-band-bracket')];
    const pageIndices = brackets.map((bracket) =>
      Number(bracket.closest<HTMLElement>('[data-page-index]')?.dataset['pageIndex'])
    );
    expect(pageIndices).toEqual(Array.from({ length: pages }, (_unused, index) => index));
  });

  test('a plain editor paints no label and no bracket', async () => {
    const { container } = await mount();
    expect(labels(container)).toEqual([]);
    expect(container.querySelectorAll('.docx-template-band-bracket')).toHaveLength(0);
    expect(
      container.querySelectorAll('.docx-content-control-chrome[data-template-kind]')
    ).toHaveLength(0);
  });

  test('turning the design view off removes the labels and the brackets', async () => {
    const { fixture, container, editor } = await mount();
    const designer = await createTemplateDesigner(editor);
    designer.setDesignView(true);
    await settle(fixture);
    expect(labels(container).length).toBeGreaterThan(0);
    expect(container.querySelectorAll('.docx-template-band-bracket').length).toBeGreaterThan(0);

    designer.setDesignView(false);
    await settle(fixture);
    expect(labels(container)).toEqual([]);
    expect(container.querySelectorAll('.docx-template-band-bracket')).toHaveLength(0);
  });

  test('the saved template holds no label and no bracket', async () => {
    const { fixture, editor } = await mount();
    const plain = new Uint8Array(await editor.save());
    const designer = await createTemplateDesigner(editor);
    designer.setDesignView(true);
    await settle(fixture);

    const designed = new Uint8Array(await editor.save());
    // The design view is paint only: the saved bytes are the bytes of the same document
    // saved without it.
    expect(designed).toEqual(plain);
  });

  test('the PDF export in design view converts the template without the design chrome', async () => {
    const { fixture, editor } = await mount();
    const plain = new Uint8Array(await editor.save());
    const designer = await createTemplateDesigner(editor);
    designer.setDesignView(true);
    await settle(fixture);

    // The converter receives the saved DOCX and the review view, and nothing that the
    // surface painted. The PDF can show only what those bytes hold.
    const received: { source: Uint8Array; view: unknown }[] = [];
    const pdfHeader = new Uint8Array([0x25, 0x50, 0x44, 0x46, 0x2d, 0x31, 0x2e, 0x37]); // %PDF-1.7
    await runChromeExport(editor, 'pdf', {
      pdf: async (source, view) => {
        received.push({ source, view });
        return { bytes: pdfHeader };
      },
    });
    expect(received).toHaveLength(1);
    expect(received[0]!.source).toEqual(plain);
    expect(JSON.stringify(received[0]!.view)).not.toMatch(/template/i);
  });
});
