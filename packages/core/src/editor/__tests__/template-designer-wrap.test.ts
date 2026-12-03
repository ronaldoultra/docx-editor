// `wrapTemplateMarker` of the template designer (`report-template-designer` §3.4): the
// scenarios of "Wrap the selection as a list or a condition" and "Wrap a picture as an image
// marker".

import { describe, expect, test } from 'bun:test';
import { strToU8, zipSync } from 'fflate';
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
import { fieldCatalog } from '../../template/template-catalog.ts';
import { readTemplateSchema } from '../../template/template-schema.ts';
import { isContentControlEditorCommand, runContentControlCommand } from '../content-controls.ts';
import type { PaginatedSurface } from '../paginated-surface-contract.ts';
import {
  createTemplateDesigner,
  type TemplateDesigner,
  type TemplateDesignerResult,
} from '../template-designer.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';

const p = (text: string) => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const tr = (text: string) =>
  `<w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${p(text)}</w:tc></w:tr>`;
const tbl = (rows: string) =>
  '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>' +
  `<w:gridCol w:w="2000"/></w:tblGrid>${rows}</w:tbl>`;
const picture =
  '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
  '<wp:extent cx="914400" cy="457200"/><wp:docPr id="1" name="logo"/>' +
  `<a:graphic><a:graphicData uri="${PIC}"><pic:pic><pic:nvPicPr>` +
  '<pic:cNvPr id="0" name="logo.png"/><pic:cNvPicPr/></pic:nvPicPr>' +
  '<pic:blipFill><a:blip r:embed="rId2"/></pic:blipFill><pic:spPr/></pic:pic>' +
  '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';

/** Body: a heading, an intro, a table of four rows, a closing paragraph, and a logo. */
const BODY =
  p('Sales of the day') +
  p('Intro') +
  tbl(tr('Header') + tr('Day') + tr('Sale') + tr('Total')) +
  p('After') +
  `<w:p>${picture}</w:p>`;

function docxBytes(body: string): Uint8Array {
  const WML = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  const files: Record<string, string> = {
    '[Content_Types].xml':
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Default Extension="png" ContentType="image/png"/>' +
      `<Override PartName="/word/document.xml" ContentType="${WML}.document.main+xml"/></Types>`,
    '_rels/.rels':
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      `<Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/>` +
      '</Relationships>',
    'word/_rels/document.xml.rels':
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      `<Relationship Id="rId2" Type="${R}/image" Target="media/image1.png"/></Relationships>`,
    'word/document.xml':
      `<w:document xmlns:w="${W}" xmlns:r="${R}" xmlns:wp="${WP}" xmlns:a="${A}" ` +
      `xmlns:pic="${PIC}"><w:body>${body}<w:sectPr/></w:body></w:document>`,
  };
  const entries: Record<string, Uint8Array> = {
    'word/media/image1.png': new Uint8Array([0x89, 0x50, 0x4e, 0x47]),
  };
  for (const [name, xml] of Object.entries(files)) entries[name] = strToU8(xml);
  return zipSync(entries);
}

const SCHEMA = readTemplateSchema({
  version: 1,
  fields: {
    company: { type: 'text' },
    logo: { type: 'image' },
    'dias[].DTACOMP': { type: 'date', pattern: 'dd/MM/yyyy' },
    'dias[].vendas[].TOTAL': { type: 'currency', currency: 'BRL' },
  },
}).schema!;
const CATALOG = fieldCatalog(SCHEMA);

function paragraphsIn(node: OoxmlNode, into: OoxmlNode[] = []): OoxmlNode[] {
  if (node.kind === 'paragraph') into.push(node);
  if (node.kind !== 'textValue') for (const child of node.children) paragraphsIn(child, into);
  return into;
}

interface Harness {
  readonly session: TreeDocxSession;
  readonly designer: TemplateDesigner;
  /** The id of the body paragraph with this text, or the last paragraph for `null`. */
  id(text: string | null): string;
  select(from: [string | null, number], to?: [string | null, number]): void;
  /** Each control: its tag, level, and the texts of the paragraphs it holds. */
  controls(): { tag: string | undefined; level: string; texts: (string | null)[] }[];
  fingerprint(): string;
}

/** A real tree session behind a surface with only what the designer and the commands read. */
async function harness(): Promise<Harness> {
  const opened = openTreeSession(docxBytes(BODY));
  if (!opened.ok) throw new Error(`open failed: ${opened.reason}`);
  const session = opened.session;
  const id = (text: string | null): string => {
    const part = session.part();
    const all = paragraphsIn(part.root);
    const found =
      text === null ? all.at(-1) : all.find((n) => paragraphTextOf(part, n.id) === text);
    if (!found) throw new Error(`no paragraph "${text}"`);
    return found.id;
  };
  let selection: SemanticSelection = {
    anchor: { paragraphId: id('Intro'), offset: 0 },
    head: { paragraphId: id('Intro'), offset: 0 },
  };
  const surface = {
    session,
    state: () => ({ selection }),
    flushPendingInput: () => {},
    layout: () => ({}),
  } as unknown as PaginatedSurface;
  const exec = (command: EditorCommand): ExecResult => {
    if (!isContentControlEditorCommand(command)) throw new Error(`unexpected ${command.type}`);
    return runContentControlCommand(command, surface, 'edit');
  };
  const designer = await createTemplateDesigner(
    { surface, exec },
    { title: (kind, path) => `${kind}: ${path}`, catalog: () => CATALOG }
  );
  return {
    session,
    designer,
    id,
    select(from, to = from) {
      selection = {
        anchor: { paragraphId: id(from[0]), offset: from[1] },
        head: { paragraphId: id(to[0]), offset: to[1] },
      };
    },
    controls: () => {
      const part = session.part();
      return contentControlsIn(part.root).map((entry) => ({
        tag: contentControlPropertiesOf(entry.node).tag,
        level: contentControlLevelOf(entry.node),
        texts: paragraphsIn(entry.node).map((n) => paragraphTextOf(part, n.id)),
      }));
    },
    fingerprint: () => canonicalOoxmlFingerprint(session.part()),
  };
}

function expectRefused(result: TemplateDesignerResult, code: string): void {
  expect(result.ok).toBe(false);
  if (!result.ok) expect(result.code).toBe(code);
}

describe('wrapTemplateMarker: lists and conditions', () => {
  test('rows 2 to 4 of a table wrap as the row-level list dias', async () => {
    const h = await harness();
    h.select(['Day', 0], ['Total', 5]);
    const result = h.designer.wrapTemplateMarker({ kind: 'list', path: 'dias' });
    expect(result).toEqual({ ok: true, changed: true, path: 'dias' });
    expect(h.controls()).toEqual([
      { tag: 'dx:list:dias', level: 'row', texts: ['Day', 'Sale', 'Total'] },
    ]);
    const alias = contentControlsIn(h.session.part().root)[0]!.node;
    expect(contentControlPropertiesOf(alias).alias).toBe('list: dias');
  });

  test('a nested list inside the dias band is written relative to the band', async () => {
    const h = await harness();
    h.select(['Day', 0], ['Total', 5]);
    expect(h.designer.wrapTemplateMarker({ kind: 'list', path: 'dias' }).ok).toBe(true);
    h.select(['Sale', 0], ['Total', 0]);
    expect(h.designer.scopeAt()).toBe('dias[]');
    const result = h.designer.wrapTemplateMarker({ kind: 'list', path: 'dias[].vendas[]' });
    expect(result).toMatchObject({ ok: true, path: 'vendas' });
    expect(h.controls().map((c) => [c.tag, c.texts])).toEqual([
      ['dx:list:dias', ['Day', 'Sale', 'Total']],
      ['dx:list:vendas', ['Sale', 'Total']],
    ]);
  });

  test('a caret in a table cell wraps its row', async () => {
    const h = await harness();
    h.select(['Sale', 1]);
    expect(h.designer.wrapTemplateMarker({ kind: 'if', path: 'company' }).ok).toBe(true);
    expect(h.controls()).toEqual([{ tag: 'dx:if:company', level: 'row', texts: ['Sale'] }]);
  });

  test('a list over three words in one paragraph is refused with invalid-level', async () => {
    const h = await harness();
    const before = h.fingerprint();
    h.select(['Sales of the day', 0], ['Sales of the day', 12]);
    expectRefused(h.designer.wrapTemplateMarker({ kind: 'list', path: 'dias' }), 'invalid-level');
    expect(h.fingerprint()).toBe(before);
  });

  test('a list path that is not a list is refused with not-a-list', async () => {
    const h = await harness();
    const before = h.fingerprint();
    h.select(['Day', 0], ['Total', 5]);
    expectRefused(h.designer.wrapTemplateMarker({ kind: 'list', path: 'company' }), 'not-a-list');
    expect(h.fingerprint()).toBe(before);
  });

  test('a condition over text in one paragraph is an inline control', async () => {
    const h = await harness();
    h.select(['Sales of the day', 10], ['Sales of the day', 16]);
    const result = h.designer.wrapTemplateMarker({ kind: 'unless', path: 'company' });
    expect(result).toMatchObject({ ok: true, path: 'company' });
    const [control] = h.controls();
    expect(control).toMatchObject({ tag: 'dx:unless:company', level: 'inline' });
    // The wrapped words keep their text: the paragraph reads the same.
    expect(paragraphTextOf(h.session.part(), h.id('Sales of the day'))).toBe('Sales of the day');
  });

  test('a condition over paragraphs and a whole table is a block control', async () => {
    const h = await harness();
    h.select(['Intro', 0], ['After', 2]);
    expect(h.designer.wrapTemplateMarker({ kind: 'if', path: 'company' }).ok).toBe(true);
    expect(h.controls()).toEqual([
      {
        tag: 'dx:if:company',
        level: 'block',
        texts: ['Intro', 'Header', 'Day', 'Sale', 'Total', 'After'],
      },
    ]);
  });

  test('a selection that is part rows and part text after the table is refused', async () => {
    const h = await harness();
    const before = h.fingerprint();
    h.select(['Sale', 0], ['After', 2]);
    expectRefused(h.designer.wrapTemplateMarker({ kind: 'if', path: 'company' }), 'invalid-level');
    expect(h.fingerprint()).toBe(before);
  });

  test('a path outside the scope is refused with out-of-scope', async () => {
    const h = await harness();
    h.select(['Day', 0], ['Total', 5]);
    h.designer.wrapTemplateMarker({ kind: 'list', path: 'dias' });
    h.select(['Intro', 0]);
    expectRefused(
      h.designer.wrapTemplateMarker({ kind: 'if', path: 'dias[].DTACOMP' }),
      'out-of-scope'
    );
  });

  test('a field is inserted, not wrapped', async () => {
    const h = await harness();
    const wrap = { kind: 'field', path: 'company' } as unknown as Parameters<
      TemplateDesigner['wrapTemplateMarker']
    >[0];
    expectRefused(h.designer.wrapTemplateMarker(wrap), 'invalid-level');
  });
});

describe('wrapTemplateMarker: images', () => {
  test('the inline logo wraps in a picture control with the tag dx:image:logo', async () => {
    const h = await harness();
    h.select([null, 0], [null, 1]);
    const result = h.designer.wrapTemplateMarker({ kind: 'image', path: 'logo' });
    expect(result).toEqual({ ok: true, changed: true, path: 'logo' });
    const [entry] = contentControlsIn(h.session.part().root);
    const properties = contentControlPropertiesOf(entry!.node);
    expect(properties.tag).toBe('dx:image:logo');
    expect(properties.type).toBe('picture');
  });

  test('a path with no schema entry is accepted as an image', async () => {
    const h = await harness();
    h.select([null, 0], [null, 1]);
    expect(h.designer.wrapTemplateMarker({ kind: 'image', path: 'stamp' })).toMatchObject({
      ok: true,
      path: 'stamp',
    });
  });

  test('a text path is refused with not-an-image', async () => {
    const h = await harness();
    h.select([null, 0], [null, 1]);
    expectRefused(
      h.designer.wrapTemplateMarker({ kind: 'image', path: 'company' }),
      'not-an-image'
    );
  });

  test('a range with text and no picture is refused by the store', async () => {
    const h = await harness();
    const before = h.fingerprint();
    h.select(['Intro', 0], ['Intro', 5]);
    const result = h.designer.wrapTemplateMarker({ kind: 'image', path: 'logo' });
    expect(result.ok).toBe(false);
    expect(h.fingerprint()).toBe(before);
  });
});
