// A list table from the designer through save, reopen, and fill (`report-designer-priorities`
// task 2.3): the table saves, reopens in the designer with the same outline, and fills with
// the sample sales data of the "Sales by date" fixture.

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { strToU8, zipSync } from 'fflate';
import { openTreeSession, type TreeDocxSession } from '../../binding/tree-session.ts';
import type { EditorCommand, ExecResult } from '../../contracts/editor.ts';
import type { SemanticSelection } from '../../layout/semantic-interaction.ts';
import { contentControlsIn } from '../../store/package/content-control-nodes.ts';
import type { OoxmlNode } from '../../store/package/ooxml-tree.ts';
import { paragraphTextOf } from '../../store/store/paragraph-model-text.ts';
import type { StoryScope } from '../../store/store/tree-package-store.ts';
import { fieldCatalog } from '../../template/template-catalog.ts';
import { fillTemplate } from '../../template/template-fill.ts';
import { readTemplateSchema } from '../../template/template-schema.ts';
import { validateTemplate } from '../../template/template-validate.ts';
import type { PaginatedSurface } from '../paginated-surface-contract.ts';
import { createTemplateDesigner, type TemplateDesigner } from '../template-designer.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const FIXTURES = new URL('../../template/__tests__/fixtures/', import.meta.url);

const SCHEMA = JSON.parse(
  readFileSync(new URL('sales-by-date.schema.json', FIXTURES), 'utf8')
) as unknown;
const DATA = JSON.parse(readFileSync(new URL('sales-by-date.json', FIXTURES), 'utf8')) as {
  formas: { FORMA: string; QTD: number; TOTAL: number }[];
};
const CATALOG = fieldCatalog(readTemplateSchema(SCHEMA).schema!);

const p = (text: string) => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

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
    'word/document.xml': `<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${body}<w:sectPr/></w:body></w:document>`,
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

function nodesNamed(node: OoxmlNode, localName: string, into: OoxmlNode[] = []): OoxmlNode[] {
  if (node.kind === 'textValue') return into;
  if (node.localName === localName) into.push(node);
  for (const child of node.children) nodesNamed(child, localName, into);
  return into;
}

/** The texts of each table row of the body, one array for each row. */
function rowTexts(session: TreeDocxSession): (string | null)[][] {
  const part = session.part();
  return nodesNamed(part.root, 'tr').map((row) =>
    paragraphsIn(row).map((n) => paragraphTextOf(part, n.id))
  );
}

/** A designer over a real tree session, behind a surface with only what the designer reads. */
async function designerOver(bytes: Uint8Array) {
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
    state: () => ({ selection, lastRejection: null }),
    setSelection: (next: SemanticSelection) => {
      selection = next;
    },
    flushPendingInput: () => {},
    layout: () => ({}),
    sectionPropertiesAt: () => ({
      pageSize: { widthTwips: 11906, heightTwips: 16838 },
      margins: { leftTwips: 1134, rightTwips: 1134, gutterTwips: 0 },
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
    { catalog: () => CATALOG, validationDelayMs: 0 }
  );
  const caret = (offset: number) => {
    const at = { paragraphId: first, offset };
    selection = { anchor: at, head: at };
  };
  return { session, designer, caret };
}

function outlineOf(designer: TemplateDesigner) {
  return designer
    .templateMarkers()
    .map((entry) => [entry.kind, entry.path, entry.level, entry.scope]);
}

/** A template with one list table of `formas`, designed through the facade, then saved. */
async function designedTemplate() {
  const { session, designer, caret } = await designerOver(
    docxBytes(p('Formas de pagamento') + p('Fim'))
  );
  caret('Formas de pagamento'.length);
  const result = designer.insertListTable({
    list: 'formas',
    columns: [
      { path: 'formas[].FORMA', label: 'Forma' },
      { path: 'formas[].QTD', label: 'Qtd.' },
      { path: 'formas[].TOTAL', label: 'Total' },
    ],
  });
  if (!result.ok) throw new Error(`designer refused: ${result.code} ${result.reason}`);
  return { bytes: session.save(), outline: outlineOf(designer) };
}

describe('a designed list table through save, reopen, and fill', () => {
  test('the saved table reopens in the designer with the same outline', async () => {
    const { bytes, outline } = await designedTemplate();
    expect(outline).toEqual([
      ['list', 'formas', 'row', ''],
      ['field', 'FORMA', 'inline', 'formas[]'],
      ['field', 'QTD', 'inline', 'formas[]'],
      ['field', 'TOTAL', 'inline', 'formas[]'],
    ]);
    const reopened = await designerOver(bytes);
    expect(outlineOf(reopened.designer)).toEqual(outline);
    expect(rowTexts(reopened.session)).toEqual([
      ['Forma', 'Qtd.', 'Total'],
      ['FORMA', 'QTD', 'TOTAL'],
    ]);
  });

  test('the saved template validates with no error against the sales schema', async () => {
    const { bytes } = await designedTemplate();
    const { problems } = validateTemplate(bytes, SCHEMA);
    expect(problems.filter((problem) => problem.severity === 'error')).toEqual([]);
  });

  test('the template fills with the sample sales data: one row for each item', async () => {
    const { bytes } = await designedTemplate();
    const filled = await fillTemplate(bytes, DATA, { schema: SCHEMA });
    if (!filled.ok) throw new Error(`fill refused: ${filled.code}`);
    expect(filled.warnings).toEqual([]);
    const opened = openTreeSession(filled.bytes);
    if (!opened.ok) throw new Error(opened.reason);
    const rows = rowTexts(opened.session);
    expect(rows).toHaveLength(1 + DATA.formas.length);
    expect(rows[0]).toEqual(['Forma', 'Qtd.', 'Total']);
    expect(rows.slice(1).map((row) => row.slice(0, 2))).toEqual(
      DATA.formas.map((item) => [item.FORMA, String(item.QTD)])
    );
    expect(rows[1]![2]).toContain('69,57');
    // The header row still repeats on each page, and no control is left in the report.
    expect(nodesNamed(opened.session.part().root, 'tblHeader')).toHaveLength(1);
    expect(contentControlsIn(opened.session.part().root)).toEqual([]);
  });
});
