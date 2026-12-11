// `retagTemplateMarker` and `removeTemplateMarker` of the template designer
// (`report-template-designer` §3.5): the scenarios of "Change and remove a marker", and a Word
// repeating section that keeps its form after a rename and a save.

import { describe, expect, test } from 'bun:test';
import { strToU8, zipSync } from 'fflate';
import { readFileSync } from 'node:fs';
import { openTreeSession, type TreeDocxSession } from '../../binding/tree-session.ts';
import type { EditorCommand, ExecResult } from '../../contracts/editor.ts';
import type { SemanticSelection } from '../../layout/semantic-interaction.ts';
import {
  contentControlLevelOf,
  contentControlPropertiesOf,
  contentControlsIn,
} from '../../store/package/content-control-nodes.ts';
import { canonicalOoxmlFingerprint } from '../../store/package/ooxml-serialize.ts';
import type { OoxmlNode } from '../../store/package/ooxml-tree.ts';
import { paragraphTextOf } from '../../store/store/paragraph-model-text.ts';
import type { TreeDocOp } from '../../store/store/tree-op-types.ts';
import { isContentControlEditorCommand, runContentControlCommand } from '../content-controls.ts';
import type { PaginatedSurface } from '../paginated-surface-contract.ts';
import { storyScopeOfNodeId } from '../surface-scope.ts';
import {
  createTemplateDesigner,
  type TemplateDesigner,
  type TemplateDesignerResult,
  type TemplateOutlineEntry,
} from '../template-designer.ts';

const FIXTURE = new URL(
  '../../template/__tests__/fixtures/template-sales-by-date.docx',
  import.meta.url
);
const HEADING = '/word/document.xml#0.0.1'; // "Formas de pagamento", at the root

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const W15 = 'http://schemas.microsoft.com/office/word/2012/wordml';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

const p = (text: string) => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const tr = (text: string) =>
  `<w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${p(text)}</w:tc></w:tr>`;
const item = (row: string) =>
  `<w:sdt><w:sdtPr><w15:repeatingSectionItem/></w:sdtPr><w:sdtContent>${row}</w:sdtContent></w:sdt>`;

/** A table whose rows 2 and 3 are a Word repeating section tagged `dx:list:dias`. */
const SECTION_BODY =
  '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>' +
  '<w:gridCol w:w="2000"/></w:tblGrid>' +
  tr('Header') +
  '<w:sdt><w:sdtPr><w:alias w:val="Dias"/><w:tag w:val="dx:list:dias"/>' +
  '<w15:repeatingSection/></w:sdtPr><w:sdtContent>' +
  item(tr('[DTACOMP]')) +
  item(tr('[TOTAL]')) +
  '</w:sdtContent></w:sdt></w:tbl>' +
  p('After');

function docxBytes(body: string): Uint8Array {
  const WML = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  const files: Record<string, string> = {
    '[Content_Types].xml':
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      `<Override PartName="/word/document.xml" ContentType="${WML}.document.main+xml"/></Types>`,
    '_rels/.rels':
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      `<Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/>` +
      '</Relationships>',
    'word/document.xml':
      `<w:document xmlns:w="${W}" xmlns:w15="${W15}" xmlns:r="${R}">` +
      `<w:body>${body}<w:sectPr/></w:body></w:document>`,
  };
  const entries: Record<string, Uint8Array> = {};
  for (const [name, xml] of Object.entries(files)) entries[name] = strToU8(xml);
  return zipSync(entries);
}

function paragraphsIn(node: OoxmlNode, into: OoxmlNode[] = []): OoxmlNode[] {
  if (node.kind === 'paragraph') into.push(node);
  if (node.kind !== 'textValue') for (const child of node.children) paragraphsIn(child, into);
  return into;
}

interface Harness {
  readonly session: TreeDocxSession;
  readonly designer: TemplateDesigner;
  select(paragraphId: string, start: number, end?: number): void;
  marker(path: string): TemplateOutlineEntry;
  /** Each control of the body: tag, title, type, level, and the texts of its paragraphs. */
  controls(): {
    tag: string | undefined;
    alias: string | undefined;
    type: string;
    level: string;
    texts: (string | null)[];
  }[];
  bodyTexts(): (string | null)[];
  fingerprint(): string;
}

/**
 * A real tree session behind a surface with only what the designer and the commands read.
 * `replaceText` and `deleteText` act on the selection, as the surface's own lanes do.
 */
async function harness(bytes: Uint8Array): Promise<Harness> {
  const opened = openTreeSession(bytes);
  if (!opened.ok) throw new Error(`open failed: ${opened.reason}`);
  const session = opened.session;
  const first = paragraphsIn(session.part().root)[0]!.id;
  let selection: SemanticSelection = {
    anchor: { paragraphId: first, offset: 0 },
    head: { paragraphId: first, offset: 0 },
  };
  const surface = {
    session,
    state: () => ({ selection }),
    setSelection: (next: SemanticSelection) => {
      selection = next;
    },
    flushPendingInput: () => {},
    layout: () => ({}),
  } as unknown as PaginatedSurface;

  const textOps = (text: string): TreeDocOp[] => {
    const { anchor, head } = selection;
    if (anchor.paragraphId !== head.paragraphId) throw new Error('one paragraph only');
    const paragraphId = head.paragraphId;
    const start = Math.min(anchor.offset, head.offset);
    const end = Math.max(anchor.offset, head.offset);
    return [
      ...(end > start ? [{ op: 'deleteText', paragraphId, start, end } as TreeDocOp] : []),
      ...(text ? [{ op: 'insertText', paragraphId, offset: start, text } as TreeDocOp] : []),
    ];
  };
  const exec = (command: EditorCommand): ExecResult => {
    if (isContentControlEditorCommand(command)) {
      return runContentControlCommand(command, surface, 'edit');
    }
    if (command.type !== 'replaceText' && command.type !== 'deleteText') {
      throw new Error(`unexpected ${command.type}`);
    }
    const ops = textOps(command.type === 'replaceText' ? command.text : '');
    const scope = storyScopeOfNodeId(session, selection.head.paragraphId, { kind: 'body' });
    const result = session.applyTreeOps(ops, null, null, scope);
    return result.rejected
      ? { ok: false, code: 'unsupported', reason: result.reason ?? 'rejected' }
      : { ok: true, changed: result.committed };
  };

  const designer = await createTemplateDesigner(
    { surface, exec },
    { title: (kind, path) => `${kind}: ${path}` }
  );
  return {
    session,
    designer,
    select(paragraphId, start, end = start) {
      selection = {
        anchor: { paragraphId, offset: start },
        head: { paragraphId, offset: end },
      };
    },
    marker(path) {
      const found = designer.templateMarkers().find((entry) => entry.path === path);
      if (!found) throw new Error(`no marker "${path}"`);
      return found;
    },
    controls: () => {
      const part = session.part();
      return contentControlsIn(part.root).map((entry) => {
        const properties = contentControlPropertiesOf(entry.node);
        return {
          tag: properties.tag,
          alias: properties.alias,
          type: properties.type,
          level: contentControlLevelOf(entry.node),
          texts: paragraphsIn(entry.node).map((n) => paragraphTextOf(part, n.id)),
        };
      });
    },
    bodyTexts: () => {
      const part = session.part();
      return paragraphsIn(part.root).map((n) => paragraphTextOf(part, n.id));
    },
    fingerprint: () => canonicalOoxmlFingerprint(session.part()),
  };
}

const salesHarness = () => harness(new Uint8Array(readFileSync(FIXTURE)));

function expectRefused(result: TemplateDesignerResult, code: string): void {
  expect(result.ok).toBe(false);
  if (!result.ok) expect(result.code).toBe(code);
}

describe('retagTemplateMarker', () => {
  test('a rename of the vendas list changes the tag and the title, and keeps the rows', async () => {
    const h = await salesHarness();
    const before = h.controls().find((control) => control.tag === 'dx:list:vendas')!;
    const result = h.designer.retagTemplateMarker(h.marker('vendas'), { path: 'sales' });
    expect(result).toEqual({ ok: true, changed: true, path: 'sales' });
    const after = h.controls().find((control) => control.tag === 'dx:list:sales')!;
    expect(after).toEqual({ ...before, tag: 'dx:list:sales', alias: 'list: sales' });
    expect(h.controls().some((control) => control.tag === 'dx:list:vendas')).toBe(false);
    // The outline follows the change.
    expect(h.marker('sales').kind).toBe('list');
  });

  test('a rename of a new field shows the new name, keeps the lock, and is one undo step', async () => {
    const h = await salesHarness();
    const paragraphId = paragraphsIn(h.session.part().root)[0]!.id;
    const text = () => paragraphTextOf(h.session.part(), paragraphId);
    const before = text()!;
    h.select(paragraphId, 0);
    expect(h.designer.insertTemplateMarker({ kind: 'field', path: 'title' }).ok).toBe(true);
    const inserted = h.fingerprint();
    expect(text()).toBe(`title${before}`);
    const result = h.designer.retagTemplateMarker(h.marker('title'), { path: 'company' });
    expect(result).toEqual({ ok: true, changed: true, path: 'company' });
    expect(text()).toBe(`company${before}`);
    const field = contentControlsIn(h.session.part().root)
      .map((entry) => contentControlPropertiesOf(entry.node))
      .find((properties) => properties.tag === 'dx:field:company')!;
    expect(field).toMatchObject({ lock: 'contentLocked', showingPlaceholder: true });
    h.session.undo();
    expect(h.fingerprint()).toBe(inserted);
  });

  test('a rename is one undo step', async () => {
    const h = await salesHarness();
    const before = h.fingerprint();
    h.designer.retagTemplateMarker(h.marker('vendas'), { path: 'sales' });
    expect(h.fingerprint()).not.toBe(before);
    h.session.undo();
    expect(h.fingerprint()).toBe(before);
  });

  test('a kind that the control level does not allow is refused with invalid-level', async () => {
    const h = await salesHarness();
    const before = h.fingerprint();
    // `vendas` is a row-level control: a field cannot be one.
    expectRefused(
      h.designer.retagTemplateMarker(h.marker('vendas'), { kind: 'field' }),
      'invalid-level'
    );
    expect(h.fingerprint()).toBe(before);
  });

  test('a list band can become a condition', async () => {
    const h = await salesHarness();
    expect(h.designer.retagTemplateMarker(h.marker('produtos'), { kind: 'if' }).ok).toBe(true);
    expect(h.controls().some((control) => control.tag === 'dx:if:produtos')).toBe(true);
  });

  test('a path is written as given, so validation can report a broken one', async () => {
    const h = await salesHarness();
    const result = h.designer.retagTemplateMarker(h.marker('vendas'), { path: 'total+tax' });
    expect(result).toMatchObject({ ok: true, path: 'total+tax' });
    expect(h.controls().some((control) => control.tag === 'dx:list:total+tax')).toBe(true);
    expectRefused(
      h.designer.retagTemplateMarker(h.marker('produtos'), { path: '' }),
      'invalid-path'
    );
    expectRefused(
      h.designer.retagTemplateMarker(h.marker('produtos'), { path: 'a}}b' }),
      'invalid-path'
    );
  });

  test('an entry of an older outline is refused with unknown-marker', async () => {
    const h = await salesHarness();
    const old = h.marker('vendas');
    h.designer.retagTemplateMarker(old, { path: 'sales' });
    expectRefused(h.designer.retagTemplateMarker(old, { path: 'again' }), 'unknown-marker');
  });

  test('a keyword gets its new text', async () => {
    const h = await salesHarness();
    h.select(HEADING, 0);
    expect(h.designer.insertTemplateMarker({ kind: 'keyword', path: 'title' }).ok).toBe(true);
    const keyword = h.marker('title');
    expect(h.designer.retagTemplateMarker(keyword, { path: 'company' }).ok).toBe(true);
    expect(paragraphTextOf(h.session.part(), HEADING)).toBe('{{ company }}Formas de pagamento');
    expectRefused(
      h.designer.retagTemplateMarker(h.marker('company'), { kind: 'list' }),
      'invalid-level'
    );
  });
});

describe('removeTemplateMarker', () => {
  test('a removed row list leaves its rows in the table with no control', async () => {
    const h = await salesHarness();
    const texts = h.bodyTexts();
    const rows = h.controls().find((control) => control.tag === 'dx:list:produtos')!.texts;
    const result = h.designer.removeTemplateMarker(h.marker('produtos'));
    expect(result).toMatchObject({ ok: true, changed: true });
    expect(h.controls().some((control) => control.tag === 'dx:list:produtos')).toBe(false);
    expect(h.bodyTexts()).toEqual(texts);
    // The rows are still in the band around them.
    const vendas = h.controls().find((control) => control.tag === 'dx:list:vendas')!;
    for (const text of rows) expect(vendas.texts).toContain(text);
  });

  test('a removal is one undo step', async () => {
    const h = await salesHarness();
    const before = h.fingerprint();
    h.designer.removeTemplateMarker(h.marker('produtos'));
    h.session.undo();
    expect(h.fingerprint()).toBe(before);
  });

  test('a removed keyword takes its text with it', async () => {
    const h = await salesHarness();
    h.select(HEADING, 0);
    h.designer.insertTemplateMarker({ kind: 'keyword', path: 'title' });
    const keyword = h.marker('title');
    expect(h.designer.removeTemplateMarker(keyword).ok).toBe(true);
    expect(paragraphTextOf(h.session.part(), HEADING)).toBe('Formas de pagamento');
  });
});

describe('a Word repeating section', () => {
  test('keeps its form after a rename and a save', async () => {
    const h = await harness(docxBytes(SECTION_BODY));
    const result = h.designer.retagTemplateMarker(h.marker('dias'), { path: 'days' });
    expect(result).toMatchObject({ ok: true, path: 'days' });

    const reopened = await harness(h.session.save());
    const [section, ...items] = reopened.controls();
    expect(section).toMatchObject({
      tag: 'dx:list:days',
      alias: 'list: days',
      type: 'repeatingSection',
      level: 'row',
      texts: ['[DTACOMP]', '[TOTAL]'],
    });
    expect(items.map((control) => control.type)).toEqual([
      'repeatingSectionItem',
      'repeatingSectionItem',
    ]);
    expect(reopened.marker('days').kind).toBe('list');
  });

  test('a removal takes the items with it in one undo step, and the rows stay', async () => {
    const h = await harness(docxBytes(SECTION_BODY));
    const before = h.fingerprint();
    const texts = h.bodyTexts();
    expect(h.designer.removeTemplateMarker(h.marker('dias')).ok).toBe(true);
    expect(h.controls()).toEqual([]);
    expect(h.bodyTexts()).toEqual(texts);
    h.session.undo();
    expect(h.fingerprint()).toBe(before);
  });
});

describe('a control whose tag cannot be read', () => {
  const invalidEntries = (h: Harness) =>
    h.designer.templateMarkers().filter((entry) => entry.kind === 'invalid');

  test('a broken path stays in the outline as an invalid entry, in document order', async () => {
    const h = await salesHarness();
    const vendas = h.marker('vendas');
    h.designer.retagTemplateMarker(vendas, { path: 'total+tax' });

    const outline = h.designer.templateMarkers();
    const invalid = outline.find((entry) => entry.nodeId === vendas.nodeId)!;
    expect(invalid).toMatchObject({
      index: vendas.index,
      form: 'control',
      kind: 'invalid',
      problem: 'invalid-path',
      taggedKind: 'list',
      path: 'total+tax',
      tag: 'dx:list:total+tax',
      level: 'row',
      scope: 'dias[]',
      parent: h.marker('dias').index,
    });
    expect(invalid.selection).toEqual(vendas.selection);
    expect(outline.map((entry) => entry.index)).toEqual(outline.map((_, at) => at));
    // The markers inside it now resolve in the scope of the list around it.
    expect(h.marker('produtos')).toMatchObject({ scope: 'dias[]', parent: h.marker('dias').index });
  });

  test('a retag with a path fixes it in one undo step, and keeps the kind of its tag', async () => {
    const h = await salesHarness();
    const vendas = h.marker('vendas');
    h.designer.retagTemplateMarker(vendas, { path: 'total+tax' });
    const broken = h.fingerprint();
    const invalid = invalidEntries(h)[0]!;

    expect(h.designer.retagTemplateMarker(invalid, { path: 'vendas' })).toMatchObject({
      ok: true,
      path: 'vendas',
    });
    expect(invalidEntries(h)).toEqual([]);
    expect(h.marker('vendas')).toMatchObject({ kind: 'list', nodeId: vendas.nodeId });
    expect(h.marker('produtos').scope).toBe('dias[].vendas[]');
    h.session.undo();
    expect(h.fingerprint()).toBe(broken);
  });

  test('an unknown kind needs a kind in the change', async () => {
    const tagged = `<w:sdt><w:sdtPr><w:alias w:val="Items"/><w:tag w:val="dx:loop:items"/></w:sdtPr><w:sdtContent>${p('Item')}</w:sdtContent></w:sdt>`;
    const h = await harness(docxBytes(tagged + p('After')));
    const [invalid] = invalidEntries(h);
    expect(invalid).toMatchObject({ problem: 'invalid-tag', path: 'items', level: 'block' });
    expect(invalid!.taggedKind).toBeUndefined();

    expectRefused(h.designer.retagTemplateMarker(invalid!, { path: 'items' }), 'invalid-level');
    expectRefused(
      h.designer.retagTemplateMarker(invalid!, { kind: 'image', path: 'items' }),
      'invalid-level'
    );
    expect(h.designer.retagTemplateMarker(invalid!, { kind: 'list' }).ok).toBe(true);
    expect(h.controls()).toMatchObject([{ tag: 'dx:list:items', alias: 'list: items' }]);
  });

  test('a removal takes the control and keeps its content', async () => {
    const tagged = `<w:sdt><w:sdtPr><w:tag w:val="dx:field:a+b"/><w:text/></w:sdtPr><w:sdtContent>${p('Value')}</w:sdtContent></w:sdt>`;
    const h = await harness(docxBytes(tagged + p('After')));
    const [invalid] = invalidEntries(h);
    expect(invalid).toMatchObject({ problem: 'invalid-path', taggedKind: 'field' });
    expect(h.designer.removeTemplateMarker(invalid!).ok).toBe(true);
    expect(h.controls()).toEqual([]);
    expect(h.bodyTexts()).toEqual(['Value', 'After']);
  });
});
