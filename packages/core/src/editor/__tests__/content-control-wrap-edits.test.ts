// The `wrapBlocksInContentControl` and `wrapRowsInContentControl` edits, and the collaboration
// journal of the three new store paths (`report-template-designer` §1.4).

import { describe, expect, test } from 'bun:test';
import { strToU8, zipSync } from 'fflate';
import type { CanonicalPrimitiveJournal } from '../../store/package/canonical-primitive-journal.ts';
import { observeCanonicalPrimitiveJournal } from '../../store/package/canonical-primitive-capture.ts';
import { readOoxmlPackage, type OoxmlPackage } from '../../store/package/ooxml-package.ts';
import type { OoxmlNode, OoxmlPart } from '../../store/package/ooxml-tree.ts';
import { TreePackageStore } from '../../store/store/tree-package-store.ts';
import type { TreeDocOp } from '../../store/store/tree-op-types.ts';
import { validateTreeOp } from '../../store/store/tree-op-validate.ts';
import { COLLABORATION_UNCOVERED } from '../../store/store/collaboration-coverage-contract.ts';
import {
  resolveContentControlWrap,
  type WrapContentControlCommand,
} from '../content-control-wrap.ts';
import type { PaginatedSurface } from '../paginated-surface-contract.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const DOCUMENT = '/word/document.xml';

const p = (text: string) => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const tc = (inner: string) =>
  `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${inner}</w:tc>`;
const tr = (text: string, inner = p(text)) => `<w:tr>${tc(inner)}</w:tr>`;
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

/** Body: A, B, C, a table of rows r1..r4 (r2 holds a nested table), D, and a picture. */
const BODY =
  p('A') +
  p('B') +
  p('C') +
  tbl(tr('r1') + tr('r2', tbl(tr('n1') + tr('n2')) + p('r2')) + tr('r3') + tr('r4')) +
  p('D') +
  `<w:p>${picture}</w:p>`;

function docx(body: string): OoxmlPackage {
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
  const result = readOoxmlPackage(zipSync(entries));
  if (!result.ok) throw new Error(`package read failed: ${result.reason}`);
  return result.package;
}

const textOf = (node: OoxmlNode): string =>
  node.kind === 'textValue' ? node.value : node.children.map(textOf).join('');

function findAll(node: OoxmlNode, kind: OoxmlNode['kind'], found: OoxmlNode[] = []): OoxmlNode[] {
  if (node.kind === kind) found.push(node);
  if (node.kind !== 'textValue') for (const child of node.children) findAll(child, kind, found);
  return found;
}

/** The paragraph with exactly this text. */
function paragraph(part: OoxmlPart, text: string): OoxmlNode {
  const found = findAll(part.root, 'paragraph').filter((node) => textOf(node) === text);
  if (found.length !== 1) throw new Error(`expected one paragraph "${text}"`);
  return found[0]!;
}

/** The row with a paragraph of this text directly in one of its cells. */
function row(part: OoxmlPart, text: string): OoxmlNode {
  const direct = (node: OoxmlNode): OoxmlNode[] => (node.kind === 'textValue' ? [] : node.children);
  const found = findAll(part.root, 'tableRow').find((node) =>
    direct(node).some((cell) =>
      direct(cell).some((child) => child.kind === 'paragraph' && textOf(child) === text)
    )
  );
  if (!found) throw new Error(`no row "${text}"`);
  return found;
}

/** A surface with only what the wrap resolution reads: the selection and the session. */
function surfaceOver(pkg: OoxmlPackage, anchor: string, head: string): PaginatedSurface {
  const part = pkg.parts.get(DOCUMENT)!;
  const point = (text: string) => ({ paragraphId: paragraph(part, text).id, offset: 0 });
  return {
    state: () => ({ selection: { anchor: point(anchor), head: point(head) } }),
    session: { part: () => part, currentPackage: () => pkg },
  } as unknown as PaginatedSurface;
}

function resolvedOp(
  pkg: OoxmlPackage,
  anchor: string,
  head: string,
  type: WrapContentControlCommand['type']
): TreeDocOp {
  const resolution = resolveContentControlWrap(surfaceOver(pkg, anchor, head), {
    type,
    tag: 'dx:list:x',
    title: 'x',
  });
  if (!resolution.ok) throw new Error(`refused: ${resolution.reason}`);
  return resolution.op;
}

describe('wrap edits resolve a range to the store op', () => {
  const pkg = docx(BODY);
  const part = pkg.parts.get(DOCUMENT)!;
  const table = findAll(part.root, 'table')[0]!;

  test('two paragraphs, in either selection direction, with the tag and the title', () => {
    const expected = {
      op: 'wrapBlocksInContentControl',
      firstBlockId: paragraph(part, 'B').id,
      lastBlockId: paragraph(part, 'C').id,
      tag: 'dx:list:x',
      alias: 'x',
    };
    expect(resolvedOp(pkg, 'B', 'C', 'wrapBlocksInContentControl')).toEqual(expected);
    expect(resolvedOp(pkg, 'C', 'B', 'wrapBlocksInContentControl')).toEqual(expected);
  });

  test('a range from a body paragraph into a cell wraps the whole table', () => {
    const op = resolvedOp(pkg, 'C', 'r3', 'wrapBlocksInContentControl');
    expect(op).toMatchObject({ firstBlockId: paragraph(part, 'C').id, lastBlockId: table.id });
    expect(validateTreeOp(part, op)).toBeNull();
  });

  test('rows of one table, in either direction', () => {
    const expected = {
      op: 'wrapRowsInContentControl',
      tableId: table.id,
      firstRowId: row(part, 'r1').id,
      lastRowId: row(part, 'r3').id,
    };
    expect(resolvedOp(pkg, 'r1', 'r3', 'wrapRowsInContentControl')).toMatchObject(expected);
    expect(resolvedOp(pkg, 'r3', 'r1', 'wrapRowsInContentControl')).toMatchObject(expected);
  });

  test('an end in a nested table climbs to its row in the outer table', () => {
    const op = resolvedOp(pkg, 'n2', 'r4', 'wrapRowsInContentControl');
    expect(op).toMatchObject({
      tableId: table.id,
      firstRowId: row(part, 'r2').id,
      lastRowId: row(part, 'r4').id,
    });
    expect(validateTreeOp(part, op)).toBeNull();
    // Both ends in the nested table: the nested table's own rows.
    const inner = resolvedOp(pkg, 'n1', 'n2', 'wrapRowsInContentControl');
    expect(inner).toMatchObject({ tableId: findAll(part.root, 'table')[1]!.id });
  });

  test('a row wrap outside one table is refused with invalidArgs', () => {
    const resolution = resolveContentControlWrap(surfaceOver(pkg, 'A', 'r1'), {
      type: 'wrapRowsInContentControl',
    });
    expect(resolution.ok).toBe(false);
    if (!resolution.ok) expect(resolution.code).toBe('invalidArgs');
  });
});

/** The journals one transaction publishes on a fresh store over `BODY`. */
function journalOf(build: (part: OoxmlPart) => TreeDocOp): {
  journals: CanonicalPrimitiveJournal[];
  before: OoxmlPart;
} {
  const pkg = docx(BODY);
  const before = pkg.parts.get(DOCUMENT)!;
  const store = new TreePackageStore(pkg, before);
  const journals: CanonicalPrimitiveJournal[] = [];
  const stop = observeCanonicalPrimitiveJournal(store, (journal) => journals.push(journal));
  const result = store.transact({ kind: 'body' }, (ctx) => {
    ctx.apply(build(before));
  });
  stop();
  if (!result.ok) throw new Error(`transaction refused: ${result.reason}`);
  return { journals, before };
}

const ops: readonly (readonly [string, (part: OoxmlPart) => TreeDocOp])[] = [
  [
    'wrapBlocksInContentControl',
    (part) => ({
      op: 'wrapBlocksInContentControl',
      firstBlockId: paragraph(part, 'B').id,
      lastBlockId: paragraph(part, 'C').id,
      tag: 'dx:if:x',
    }),
  ],
  [
    'wrapRowsInContentControl',
    (part) => ({
      op: 'wrapRowsInContentControl',
      tableId: findAll(part.root, 'table')[0]!.id,
      firstRowId: row(part, 'r1').id,
      lastRowId: row(part, 'r3').id,
      tag: 'dx:list:x',
    }),
  ],
  [
    'insertContentControl picture',
    (part) => ({
      op: 'insertContentControl',
      paragraphId: findAll(part.root, 'paragraph').at(-1)!.id,
      start: 0,
      end: 1,
      type: 'picture',
      tag: 'dx:image:logo',
    }),
  ],
];

describe('collaboration journal of the wrap ops and the picture insert', () => {
  test('no op or control type of this change is excused from coverage', () => {
    expect(COLLABORATION_UNCOVERED.opKinds.has('wrapBlocksInContentControl')).toBe(false);
    expect(COLLABORATION_UNCOVERED.opKinds.has('wrapRowsInContentControl')).toBe(false);
    expect(COLLABORATION_UNCOVERED.contentControlTypes.has('picture')).toBe(false);
  });

  for (const [name, build] of ops) {
    test(`${name} publishes one deterministic journal that moves the wrapped nodes`, () => {
      const first = journalOf(build);
      const second = journalOf(build);
      expect(first.journals).toHaveLength(1);
      // The same input gives the same journal: a peer replays what the author captured.
      expect(second.journals.map((journal) => journal.effects)).toEqual(
        first.journals.map((journal) => journal.effects)
      );
      const effects = first.journals[0]!.effects;
      // The new control arrives as new nodes.
      const created = effects.flatMap((effect) =>
        effect.kind === 'putNode' ? [effect.descriptor] : []
      );
      expect(created.some((node) => node.kind === 'contentControl')).toBe(true);
      // No existing node is created again: the wrapped content keeps its identity on peers.
      const existing = new Set<string>();
      const index = (node: OoxmlNode): void => {
        existing.add(node.id);
        if (node.kind !== 'textValue') node.children.forEach(index);
      };
      index(first.before.root);
      expect(created.filter((node) => existing.has(node.logicalId))).toEqual([]);
    });
  }
});
