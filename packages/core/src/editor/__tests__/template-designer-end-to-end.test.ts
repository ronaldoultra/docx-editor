// The template designer end to end (`report-template-designer` §3.8, spec scenario "Fill a
// designed template"): a document with no marker becomes a template through the designer
// facade only (a field, a row band list, and a condition), is saved, and fills with no error.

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
import type { OoxmlNode } from '../../store/package/ooxml-tree.ts';
import { paragraphTextOf } from '../../store/store/paragraph-model-text.ts';
import { fieldCatalog } from '../../template/template-catalog.ts';
import { fillTemplate } from '../../template/template-fill.ts';
import { readTemplateSchema } from '../../template/template-schema.ts';
import { validateTemplate } from '../../template/template-validate.ts';
import { isContentControlEditorCommand, runContentControlCommand } from '../content-controls.ts';
import type { PaginatedSurface } from '../paginated-surface-contract.ts';
import { createTemplateDesigner, type TemplateDesigner } from '../template-designer.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

const p = (text: string) =>
  text === '' ? '<w:p/>' : `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const tc = (text: string) =>
  `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${p(text)}</w:tc>`;

/** A document with no marker: a heading, a table with a header row and an empty row, a note. */
const BODY =
  p('Report: ') +
  '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid>' +
  '<w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>' +
  `<w:tr>${tc('Name')}${tc('Quantity')}</w:tr>` +
  `<w:tr>${tc('')}${tc('')}</w:tr>` +
  '</w:tbl>' +
  p('Thank you for the order.') +
  p('End');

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
      `<w:document xmlns:w="${W}" xmlns:r="${R}">` +
      `<w:body>${body}<w:sectPr/></w:body></w:document>`,
  };
  const entries: Record<string, Uint8Array> = {};
  for (const [name, xml] of Object.entries(files)) entries[name] = strToU8(xml);
  return zipSync(entries);
}

const SCHEMA = {
  version: 1,
  locale: 'en-US',
  fields: {
    title: { type: 'text' },
    'items[].name': { type: 'text' },
    'items[].qty': { type: 'number', decimals: 0 },
    showNote: { type: 'boolean' },
  },
};
const CATALOG = fieldCatalog(readTemplateSchema(SCHEMA).schema!);

const DATA = {
  title: 'November orders',
  items: [
    { name: 'Coffee', qty: 2 },
    { name: 'Sugar', qty: 5 },
    { name: 'Rice', qty: 1 },
  ],
  showNote: true,
};

function paragraphsIn(node: OoxmlNode, into: OoxmlNode[] = []): OoxmlNode[] {
  if (node.kind === 'paragraph') into.push(node);
  if (node.kind !== 'textValue') for (const child of node.children) paragraphsIn(child, into);
  return into;
}

/** The texts of the body paragraphs, in document order. */
function bodyTexts(session: TreeDocxSession): (string | null)[] {
  const part = session.part();
  return paragraphsIn(part.root).map((node) => paragraphTextOf(part, node.id));
}

interface Design {
  readonly session: TreeDocxSession;
  readonly designer: TemplateDesigner;
  /** Put a caret in the body paragraph at `index`, in document order. */
  caret(index: number, offset: number): void;
}

/** A real tree session behind a surface with only what the designer and its commands read. */
async function design(): Promise<Design> {
  const opened = openTreeSession(docxBytes(BODY));
  if (!opened.ok) throw new Error(`open failed: ${opened.reason}`);
  const session = opened.session;
  const paragraphId = (index: number) => paragraphsIn(session.part().root)[index]!.id;
  let selection: SemanticSelection = {
    anchor: { paragraphId: paragraphId(0), offset: 0 },
    head: { paragraphId: paragraphId(0), offset: 0 },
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
  const exec = (command: EditorCommand): ExecResult => {
    if (!isContentControlEditorCommand(command)) throw new Error(`unexpected ${command.type}`);
    return runContentControlCommand(command, surface, 'edit');
  };
  const designer = await createTemplateDesigner(
    { surface, exec },
    { catalog: () => CATALOG, validationDelayMs: 0 }
  );
  return {
    session,
    designer,
    caret(index, offset) {
      const at = { paragraphId: paragraphId(index), offset };
      selection = { anchor: at, head: at };
    },
  };
}

// Body paragraphs: 0 heading, 1 "Name", 2 "Quantity", 3 and 4 the empty cells, 5 the note,
// 6 "End". A control around blocks or rows adds no paragraph, so the indices stay.
const HEADING = 0;
const NAME_CELL = 3;
const QTY_CELL = 4;
const NOTE = 5;

/** Design the template through the facade only, then save it. */
async function designedTemplate(): Promise<{ bytes: Uint8Array; designer: TemplateDesigner }> {
  const { session, designer, caret } = await design();
  const ok = (result: ReturnType<TemplateDesigner['insertTemplateMarker']>) => {
    if (!result.ok) throw new Error(`designer refused: ${result.code} ${result.reason}`);
    return result;
  };

  caret(HEADING, 'Report: '.length);
  ok(designer.insertTemplateMarker({ kind: 'field', path: 'title' }));

  caret(NAME_CELL, 0);
  ok(designer.wrapTemplateMarker({ kind: 'list', path: 'items' }));
  expect(designer.scopeAt()).toBe('items[]');
  expect(ok(designer.insertTemplateMarker({ kind: 'field', path: 'items[].name' })).path).toBe(
    'name'
  );
  caret(QTY_CELL, 0);
  expect(ok(designer.insertTemplateMarker({ kind: 'field', path: 'items[].qty' })).path).toBe(
    'qty'
  );

  caret(NOTE, 0);
  ok(designer.wrapTemplateMarker({ kind: 'if', path: 'showNote' }));

  return { bytes: session.save(), designer };
}

describe('the template designer end to end (spec "Fill a designed template")', () => {
  test('the designer writes a field, a row band list, and a condition', async () => {
    const { designer } = await designedTemplate();
    expect(
      designer.templateMarkers().map((entry) => [entry.kind, entry.path, entry.level, entry.scope])
    ).toEqual([
      ['field', 'title', 'inline', ''],
      ['list', 'items', 'row', ''],
      ['field', 'name', 'inline', 'items[]'],
      ['field', 'qty', 'inline', 'items[]'],
      ['if', 'showNote', 'block', ''],
    ]);
    const validation = await designer.validateOpenTemplate(SCHEMA);
    expect(validation!.errorCount).toBe(0);
  });

  test('the saved template validates with no error and holds no repeating section', async () => {
    const { bytes } = await designedTemplate();
    const { problems } = validateTemplate(bytes, SCHEMA);
    expect(problems.filter((problem) => problem.severity === 'error')).toEqual([]);

    const reopened = openTreeSession(bytes);
    if (!reopened.ok) throw new Error(reopened.reason);
    const controls = contentControlsIn(reopened.session.part().root).map((entry) => ({
      tag: contentControlPropertiesOf(entry.node).tag,
      type: contentControlPropertiesOf(entry.node).type,
      level: contentControlLevelOf(entry.node),
    }));
    expect(controls).toEqual([
      { tag: 'dx:field:title', type: 'plainText', level: 'inline' },
      { tag: 'dx:list:items', type: 'richText', level: 'row' },
      { tag: 'dx:field:name', type: 'plainText', level: 'inline' },
      { tag: 'dx:field:qty', type: 'plainText', level: 'inline' },
      { tag: 'dx:if:showNote', type: 'richText', level: 'block' },
    ]);
  });

  test('fillTemplate fills the saved bytes with no error', async () => {
    const { bytes } = await designedTemplate();
    const filled = await fillTemplate(bytes, DATA, { schema: SCHEMA });
    if (!filled.ok) throw new Error(`fill refused: ${filled.code}`);
    expect(filled.warnings).toEqual([]);

    const opened = openTreeSession(filled.bytes);
    if (!opened.ok) throw new Error(opened.reason);
    expect(bodyTexts(opened.session)).toEqual([
      'Report: November orders',
      'Name',
      'Quantity',
      'Coffee',
      '2',
      'Sugar',
      '5',
      'Rice',
      '1',
      'Thank you for the order.',
      'End',
    ]);
    expect(contentControlsIn(opened.session.part().root)).toEqual([]);
  });

  test('a false condition takes its paragraph out', async () => {
    const { bytes } = await designedTemplate();
    const filled = await fillTemplate(bytes, { ...DATA, showNote: false }, { schema: SCHEMA });
    if (!filled.ok) throw new Error(`fill refused: ${filled.code}`);
    const opened = openTreeSession(filled.bytes);
    if (!opened.ok) throw new Error(opened.reason);
    expect(bodyTexts(opened.session)).not.toContain('Thank you for the order.');
    expect(bodyTexts(opened.session).at(-1)).toBe('End');
  });
});
