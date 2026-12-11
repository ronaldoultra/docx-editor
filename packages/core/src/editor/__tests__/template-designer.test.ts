// The template designer facade (`report-template-designer` §3).

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import {
  contentControlPropertiesOf,
  contentControlsIn,
} from '../../store/package/content-control-nodes.ts';
import { parentNodeOf } from '../../store/package/ooxml-edit.ts';
import { readOoxmlPackage, type OoxmlPackage } from '../../store/package/ooxml-package.ts';
import type { OoxmlPart } from '../../store/package/ooxml-tree.ts';
import type { PaginatedSurface } from '../paginated-surface-contract.ts';
import { createTemplateDesigner, type TemplateDesignerHost } from '../template-designer.ts';

const FIXTURE = new URL(
  '../../template/__tests__/fixtures/template-sales-by-date.docx',
  import.meta.url
);
const DOCUMENT = '/word/document.xml';

function open(bytes: Uint8Array): OoxmlPackage {
  const result = readOoxmlPackage(bytes);
  if (!result.ok) throw new Error(`package read failed: ${result.reason}`);
  return result.package;
}

const pkg = open(new Uint8Array(readFileSync(FIXTURE)));
const body = pkg.parts.get(DOCUMENT)!;

/** The id of the paragraph that holds the inline control with this tag. */
function paragraphOfTag(part: OoxmlPart, tag: string): string {
  const entry = contentControlsIn(part.root).find(
    (control) => contentControlPropertiesOf(control.node).tag === tag
  );
  if (!entry) throw new Error(`no control ${tag}`);
  const paragraph = parentNodeOf(part, entry.node.id);
  if (paragraph?.kind !== 'paragraph') throw new Error(`${tag} is not inline`);
  return paragraph.id;
}

/** A host whose surface holds only what the designer reads: the selection and the session. */
function hostAt(paragraphId: string | null): TemplateDesignerHost {
  if (paragraphId === null) return { surface: null };
  const point = { paragraphId, offset: 0 };
  const surface = {
    state: () => ({ selection: { anchor: point, head: point } }),
    session: { part: () => body, currentPackage: () => pkg },
  } as unknown as PaginatedSurface;
  return { surface };
}

describe('scopeAt', () => {
  test('a caret in a produtos row is in the dias[].vendas[].produtos[] scope', async () => {
    const designer = await createTemplateDesigner(hostAt(paragraphOfTag(body, 'dx:field:CODIGO')));
    expect(designer.scopeAt()).toBe('dias[].vendas[].produtos[]');
  });

  test('the date row is in the dias[] scope, and the grand total row in the root scope', async () => {
    const inDias = await createTemplateDesigner(hostAt(paragraphOfTag(body, 'dx:field:DTACOMP')));
    expect(inDias.scopeAt()).toBe('dias[]');
    const total = await createTemplateDesigner(
      hostAt(paragraphOfTag(body, 'dx:count:dias.vendas'))
    );
    expect(total.scopeAt()).toBe('');
  });

  test('an explicit selection wins over the live one', async () => {
    const designer = await createTemplateDesigner(hostAt(paragraphOfTag(body, 'dx:field:DTACOMP')));
    const point = { paragraphId: paragraphOfTag(body, 'dx:field:CODIGO'), offset: 0 };
    expect(designer.scopeAt({ anchor: point, head: point })).toBe('dias[].vendas[].produtos[]');
  });

  test('no surface gives the root scope', async () => {
    const designer = await createTemplateDesigner(hostAt(null));
    expect(designer.scopeAt()).toBe('');
  });
});

describe('templateMarkers', () => {
  test('the sales template gives the nested list outline and the header fields', async () => {
    const designer = await createTemplateDesigner(hostAt(paragraphOfTag(body, 'dx:field:CODIGO')));
    const outline = designer.templateMarkers();
    const byPath = (kind: string, path: string) => {
      const found = outline.filter((entry) => entry.kind === kind && entry.path === path);
      if (found.length !== 1) throw new Error(`expected one ${kind} ${path}`);
      return found[0]!;
    };

    const dias = byPath('list', 'dias');
    const vendas = byPath('list', 'vendas');
    const produtos = byPath('list', 'produtos');
    expect(dias).toMatchObject({ level: 'row', story: 'body', scope: '', parentList: null });
    expect(vendas).toMatchObject({ level: 'row', scope: 'dias[]', parentList: dias.index });
    expect(vendas.parent).toBe(dias.index);
    expect(produtos).toMatchObject({ level: 'row', scope: 'dias[].vendas[]' });
    expect(produtos.parentList).toBe(vendas.index);
    expect(byPath('field', 'CODIGO')).toMatchObject({
      scope: 'dias[].vendas[].produtos[]',
      parentList: produtos.index,
    });

    // The header fields sit in the header story, after the body, at the root scope.
    const header = outline.filter((entry) => entry.story === 'header');
    expect(header.map((entry) => entry.path)).toEqual(
      expect.arrayContaining(['company', 'title', 'period.start', 'period.end'])
    );
    for (const entry of header) {
      expect(entry).toMatchObject({ level: 'inline', scope: '', parent: null });
    }
    // The header fields and the issue time.
    expect(header.map((entry) => entry.kind)).toEqual(['field', 'field', 'field', 'field', 'sys']);
    const firstHeader = outline.findIndex((entry) => entry.story === 'header');
    expect(outline.slice(firstHeader).every((entry) => entry.story !== 'body')).toBe(true);
    expect(outline.map((entry) => entry.index)).toEqual(outline.map((_, at) => at));
  });

  test('each entry carries a selection over its content', async () => {
    const designer = await createTemplateDesigner(hostAt(paragraphOfTag(body, 'dx:field:CODIGO')));
    const outline = designer.templateMarkers();
    const codigo = outline.find((entry) => entry.path === 'CODIGO')!;
    // `[CODIGO]` is the placeholder text of the inline control.
    expect(codigo.selection).not.toBeNull();
    const { anchor, head } = codigo.selection!;
    expect(anchor.paragraphId).toBe(head.paragraphId);
    expect(head.offset - anchor.offset).toBe('[CODIGO]'.length);
    const produtos = outline.find((entry) => entry.kind === 'list' && entry.path === 'produtos')!;
    expect(produtos.selection?.anchor.offset).toBe(0);
  });

  test('the same revision gives the same outline, and no surface gives none', async () => {
    const designer = await createTemplateDesigner(hostAt(paragraphOfTag(body, 'dx:field:CODIGO')));
    expect(designer.templateMarkers()).toBe(designer.templateMarkers());
    expect((await createTemplateDesigner(hostAt(null))).templateMarkers()).toEqual([]);
  });
});

describe('markerAt', () => {
  test('a caret in an inline field gives the field, and beside it the enclosing band', async () => {
    const paragraphId = paragraphOfTag(body, 'dx:field:DTACOMP');
    const designer = await createTemplateDesigner(hostAt(paragraphId));
    const field = designer.templateMarkers().find((entry) => entry.path === 'DTACOMP')!;
    const at = (offset: number) => {
      const point = { paragraphId, offset: field.selection!.anchor.offset + offset };
      return designer.markerAt({ anchor: point, head: point });
    };
    expect(at(1)).toBe(field);
    expect(at(-1)).toMatchObject({ kind: 'list', path: 'dias', level: 'row' });
  });

  test('the live caret in a produtos row gives the field that holds it', async () => {
    const designer = await createTemplateDesigner(hostAt(paragraphOfTag(body, 'dx:field:CODIGO')));
    expect(designer.markerAt()).toMatchObject({ kind: 'field', path: 'CODIGO' });
  });

  test('an inline aggregate holds its own text', async () => {
    const designer = await createTemplateDesigner(hostAt(null));
    const surfaceDesigner = await createTemplateDesigner(
      hostAt(paragraphOfTag(body, 'dx:field:CODIGO'))
    );
    const total = surfaceDesigner
      .templateMarkers()
      .find((entry) => entry.kind === 'sum' && entry.path === 'vendas.TOTAL')!;
    const point = { ...total.selection!.head, offset: total.selection!.head.offset - 2 };
    expect(surfaceDesigner.markerAt({ anchor: point, head: point })).toBe(total);
    expect(designer.markerAt()).toBeNull();
  });
});
