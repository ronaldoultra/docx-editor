// `insertListTable` of the template designer (`report-template-designer` "Insert a list
// table", "List table refusals", and "List table totals row").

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
import type { StoryScope } from '../../store/store/tree-package-store.ts';
import { fieldCatalog } from '../../template/template-catalog.ts';
import { readTemplateSchema } from '../../template/template-schema.ts';
import type { PaginatedSurface } from '../paginated-surface-contract.ts';
import {
  createTemplateDesigner,
  type TemplateDesigner,
  type TemplateDesignerResult,
  type TemplateListTableInsert,
} from '../template-designer.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

const p = (text: string) => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const sdt = (tag: string, content: string) =>
  `<w:sdt><w:sdtPr><w:tag w:val="${tag}"/><w:richText/></w:sdtPr>` +
  `<w:sdtContent>${content}</w:sdtContent></w:sdt>`;

/** Body: an intro, a sentence, a `dias` band, and a paragraph with an inline condition. */
const BODY =
  p('Intro') +
  p('Before after') +
  sdt('dx:list:dias', p('Day line')) +
  `<w:p>${sdt('dx:if:empresa', '<w:r><w:t>cond</w:t></w:r>')}</w:p>`;

const TABLE_GRID_STYLES =
  `<w:styles xmlns:w="${W}"><w:style w:type="table" w:styleId="TableGrid">` +
  '<w:name w:val="Table Grid"/></w:style></w:styles>';

function docxBytes(styles: string | null): Uint8Array {
  const WML = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  const files: Record<string, string> = {
    '[Content_Types].xml':
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      `<Override PartName="/word/document.xml" ContentType="${WML}.document.main+xml"/>` +
      (styles ? `<Override PartName="/word/styles.xml" ContentType="${WML}.styles+xml"/>` : '') +
      '</Types>',
    '_rels/.rels':
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      `<Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/>` +
      '</Relationships>',
    'word/_rels/document.xml.rels':
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      (styles ? `<Relationship Id="rId1" Type="${R}/styles" Target="styles.xml"/>` : '') +
      '</Relationships>',
    'word/document.xml':
      `<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${BODY}` +
      '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>' +
      '<w:pgMar w:top="1440" w:right="1000" w:bottom="1440" w:left="1000" w:gutter="0"/>' +
      '</w:sectPr></w:body></w:document>',
  };
  if (styles) files['word/styles.xml'] = styles;
  const entries: Record<string, Uint8Array> = {};
  for (const [name, xml] of Object.entries(files)) entries[name] = strToU8(xml);
  return zipSync(entries);
}

const CATALOG = fieldCatalog(
  readTemplateSchema({
    version: 1,
    fields: {
      empresa: { type: 'text' },
      'vendas[].NOTA': { type: 'text' },
      'vendas[].TOTAL': { type: 'currency', currency: 'BRL' },
      'dias[].DTACOMP': { type: 'date', pattern: 'dd/MM/yyyy' },
      'dias[].vendas[].NOTA': { type: 'text' },
      'dias[].vendas[].TOTAL': { type: 'currency', currency: 'BRL' },
    },
  }).schema!
);

const SALES: TemplateListTableInsert = {
  list: 'vendas',
  columns: [
    { path: 'vendas[].NOTA', label: 'Nota' },
    { path: 'vendas[].TOTAL', label: 'Total' },
  ],
};

function paragraphsIn(node: OoxmlNode, into: OoxmlNode[] = []): OoxmlNode[] {
  if (node.kind === 'paragraph') into.push(node);
  if (node.kind !== 'textValue') for (const child of node.children) paragraphsIn(child, into);
  return into;
}

function rowsIn(node: OoxmlNode, into: OoxmlNode[] = []): OoxmlNode[] {
  if (node.kind === 'tableRow') into.push(node);
  if (node.kind !== 'textValue') for (const child of node.children) rowsIn(child, into);
  return into;
}

interface Harness {
  readonly session: TreeDocxSession;
  readonly designer: TemplateDesigner;
  selection(): SemanticSelection;
  id(text: string): string;
  select(text: string, from: number, to?: number): void;
  /** The tag and level of each control of the body, in document order. */
  controls(): [string | undefined, string][];
  /** The texts of each table row of the body, one array for each row. */
  rows(): (string | null)[][];
  fingerprint(): string;
}

/** A real tree session behind a surface with only what the designer reads and writes. */
async function harness(styles: string | null = null): Promise<Harness> {
  const opened = openTreeSession(docxBytes(styles));
  if (!opened.ok) throw new Error(`open failed: ${opened.reason}`);
  const session = opened.session;
  const id = (text: string): string => {
    const part = session.part();
    const found = paragraphsIn(part.root).find((n) => paragraphTextOf(part, n.id) === text);
    if (!found) throw new Error(`no paragraph "${text}"`);
    return found.id;
  };
  let selection: SemanticSelection = {
    anchor: { paragraphId: id('Intro'), offset: 0 },
    head: { paragraphId: id('Intro'), offset: 0 },
  };
  const surface = {
    session,
    state: () => ({ selection, lastRejection: null }),
    setSelection: (next: SemanticSelection) => {
      selection = next;
    },
    flushPendingInput: () => {},
    layout: () => ({}),
    sectionPropertiesAt: () => ({
      pageSize: { widthTwips: 11906, heightTwips: 16838 },
      margins: { leftTwips: 1000, rightTwips: 1000, gutterTwips: 0 },
    }),
    applyCommandOps: (
      staged: (relate: (url: string) => string | null) => readonly never[] | null,
      scope: StoryScope
    ) => session.applyTreeOps(staged(() => null) ?? [], null, null, scope),
  } as unknown as PaginatedSurface;
  const exec = (command: EditorCommand): ExecResult => {
    throw new Error(`unexpected ${command.type}`);
  };
  const designer = await createTemplateDesigner(
    { surface, exec },
    { title: (kind, path) => `${kind}: ${path}`, catalog: () => CATALOG }
  );
  return {
    session,
    designer,
    selection: () => selection,
    id,
    select(text, from, to = from) {
      selection = {
        anchor: { paragraphId: id(text), offset: from },
        head: { paragraphId: id(text), offset: to },
      };
    },
    controls: () =>
      contentControlsIn(session.part().root).map((entry) => [
        contentControlPropertiesOf(entry.node).tag,
        contentControlLevelOf(entry.node),
      ]),
    rows: () => {
      const part = session.part();
      return rowsIn(part.root).map((row) =>
        paragraphsIn(row).map((n) => paragraphTextOf(part, n.id))
      );
    },
    fingerprint: () => canonicalOoxmlFingerprint(session.part()),
  };
}

function expectRefused(result: TemplateDesignerResult, code: string): void {
  expect(result.ok).toBe(false);
  if (!result.ok) expect(result.code).toBe(code);
}

describe('insertListTable', () => {
  test('the sales table: a repeating header, a vendas band with two fields, one undo', async () => {
    const h = await harness();
    h.select('Before after', 7);
    const before = h.fingerprint();
    const result = h.designer.insertListTable(SALES);
    expect(result).toEqual({ ok: true, changed: true, path: 'vendas' });
    expect(h.controls()).toEqual([
      ['dx:list:vendas', 'row'],
      ['dx:field:NOTA', 'inline'],
      ['dx:field:TOTAL', 'inline'],
      ['dx:list:dias', 'block'],
      ['dx:if:empresa', 'inline'],
    ]);
    expect(h.rows()).toEqual([
      ['Nota', 'Total'],
      ['NOTA', 'TOTAL'],
    ]);
    const header = rowsIn(h.session.part().root)[0]!;
    const trPr = header.kind === 'textValue' ? null : header.children[0];
    expect(trPr && trPr.kind !== 'textValue' ? trPr.children[0]?.localName : null).toBe(
      'tblHeader'
    );
    const fields = contentControlsIn(h.session.part().root).slice(1, 3);
    expect(fields.map((entry) => contentControlPropertiesOf(entry.node))).toMatchObject([
      { alias: 'field: NOTA', lock: 'contentLocked', type: 'plainText' },
      { alias: 'field: TOTAL', lock: 'contentLocked', type: 'plainText' },
    ]);
    // The caret goes to the paragraph after the table, which holds the text after the caret.
    const caret = h.selection().head;
    expect(paragraphTextOf(h.session.part(), caret.paragraphId)).toBe('after');
    expect(caret.offset).toBe(0);

    expect(h.session.undo()).not.toBeUndefined();
    expect(h.fingerprint()).toBe(before);
    expect(h.session.canUndo()).toBe(false);
  });

  test('a table inside the dias band writes the list relative to the band', async () => {
    const h = await harness();
    h.select('Day line', 8);
    expect(h.designer.scopeAt()).toBe('dias[]');
    const result = h.designer.insertListTable({
      list: 'dias[].vendas',
      columns: [{ path: 'dias[].vendas[].NOTA' }, { path: 'dias[].vendas[].TOTAL' }],
    });
    expect(result).toMatchObject({ ok: true, path: 'vendas' });
    expect(h.controls().slice(0, 4)).toEqual([
      ['dx:list:dias', 'block'],
      ['dx:list:vendas', 'row'],
      ['dx:field:NOTA', 'inline'],
      ['dx:field:TOTAL', 'inline'],
    ]);
    // A column with no label takes the field name.
    expect(h.rows()[0]).toEqual(['NOTA', 'TOTAL']);
  });

  test('the totals row holds the label and the sum of the chosen column', async () => {
    const h = await harness();
    h.select('Intro', 5);
    const result = h.designer.insertListTable({
      ...SALES,
      totals: { columns: ['vendas[].TOTAL'] },
    });
    expect(result.ok).toBe(true);
    expect(h.rows()).toEqual([
      ['Nota', 'Total'],
      ['NOTA', 'TOTAL'],
      ['Total', 'TOTAL'],
    ]);
    expect(h.controls().slice(0, 4)).toEqual([
      ['dx:list:vendas', 'row'],
      ['dx:field:NOTA', 'inline'],
      ['dx:field:TOTAL', 'inline'],
      ['dx:sum:vendas.TOTAL', 'inline'],
    ]);
  });

  test('the table takes the TableGrid style when styles.xml defines it', async () => {
    const styled = await harness(TABLE_GRID_STYLES);
    styled.select('Intro', 5);
    expect(styled.designer.insertListTable(SALES).ok).toBe(true);
    expect(canonicalOoxmlFingerprint(styled.session.part())).toContain('TableGrid');

    const plain = await harness();
    plain.select('Intro', 5);
    expect(plain.designer.insertListTable(SALES).ok).toBe(true);
    expect(plain.fingerprint()).not.toContain('tblStyle');
  });

  test('the grid divides the content width of the section evenly', async () => {
    const h = await harness();
    h.select('Intro', 5);
    expect(h.designer.insertListTable(SALES).ok).toBe(true);
    const widths: (string | undefined)[] = [];
    const visit = (node: OoxmlNode): void => {
      if (node.kind === 'textValue') return;
      if (node.localName === 'gridCol') widths.push(node.attributes[0]?.value);
      for (const child of node.children) visit(child);
    };
    visit(h.session.part().root);
    // (11906 - 1000 - 1000) / 2, rounded down.
    expect(widths).toEqual(['4953', '4953']);
  });
});

describe('insertListTable refusals', () => {
  test('a path that is not a list: not-a-list, and nothing changes', async () => {
    const h = await harness();
    h.select('Intro', 5);
    const before = h.fingerprint();
    expectRefused(
      h.designer.insertListTable({ list: 'empresa', columns: [{ path: 'empresa' }] }),
      'not-a-list'
    );
    expect(h.fingerprint()).toBe(before);
  });

  test('a column outside the list item: out-of-scope', async () => {
    const h = await harness();
    h.select('Intro', 5);
    const before = h.fingerprint();
    expectRefused(
      h.designer.insertListTable({ list: 'vendas', columns: [{ path: 'dias[].DTACOMP' }] }),
      'out-of-scope'
    );
    expectRefused(
      h.designer.insertListTable({ ...SALES, totals: { columns: ['vendas[].OTHER'] } }),
      'out-of-scope'
    );
    expect(h.fingerprint()).toBe(before);
  });

  test('a range selection: not-collapsed', async () => {
    const h = await harness();
    h.select('Before after', 0, 6);
    const before = h.fingerprint();
    expectRefused(h.designer.insertListTable(SALES), 'not-collapsed');
    expect(h.fingerprint()).toBe(before);
  });

  test('a caret inside an inline control: no-table-here', async () => {
    const h = await harness();
    h.select('cond', 2);
    const before = h.fingerprint();
    expectRefused(h.designer.insertListTable(SALES), 'no-table-here');
    expect(h.fingerprint()).toBe(before);
  });

  test('no column: invalidArgs', async () => {
    const h = await harness();
    h.select('Intro', 5);
    expectRefused(h.designer.insertListTable({ list: 'vendas', columns: [] }), 'invalidArgs');
  });
});
