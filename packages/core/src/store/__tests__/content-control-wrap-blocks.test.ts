// `wrapBlocksInContentControl` (`report-template-designer` §1.1).

import { describe, expect, test } from 'bun:test';
import { strToU8, zipSync } from 'fflate';
import {
  contentControlContentNodeOf,
  contentControlLevelOf,
  contentControlPropertiesOf,
} from '../package/content-control-nodes.ts';
import { readOoxmlPackage, type OoxmlPackage } from '../package/ooxml-package.ts';
import {
  canonicalOoxmlFingerprint,
  type OoxmlNode,
  type OoxmlPart,
} from '../package/ooxml-tree.ts';
import { applyTreeOp } from '../store/tree-ops.ts';
import { TreeDocumentStore } from '../store/tree-store.ts';
import { validateTreeOp } from '../store/tree-op-validate.ts';
import type { TreeDocOp } from '../store/tree-op-types.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const DOCUMENT = '/word/document.xml';

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const p = (text: string) => `<w:p>${run(text)}</w:p>`;
const boldP = (text: string) =>
  `<w:p><w:pPr><w:jc w:val="center"/></w:pPr><w:r><w:rPr><w:b/></w:rPr><w:t>${text}</w:t></w:r></w:p>`;
const tbl = (cellText: string) =>
  '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/>' +
  `</w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${p(cellText)}` +
  '</w:tc></w:tr></w:tbl>';
const sdt = (inner: string, properties = '') =>
  `<w:sdt><w:sdtPr><w:id w:val="7"/>${properties}<w:richText/></w:sdtPr>` +
  `<w:sdtContent>${inner}</w:sdtContent></w:sdt>`;

function docx(body: string): OoxmlPackage {
  const WML = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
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
    'word/document.xml': `<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr/></w:body></w:document>`,
  };
  const entries: Record<string, Uint8Array> = {};
  for (const [name, xml] of Object.entries(files)) entries[name] = strToU8(xml);
  const result = readOoxmlPackage(zipSync(entries));
  if (!result.ok) throw new Error(`package read failed: ${result.reason}`);
  return result.package;
}

const partOf = (pkg: OoxmlPackage): OoxmlPart => pkg.parts.get(DOCUMENT)!;

const textOf = (node: OoxmlNode): string =>
  node.kind === 'textValue' ? node.value : node.children.map(textOf).join('');

function bodyOf(part: OoxmlPart): OoxmlNode {
  const found = part.root.children.find(
    (child) => child.kind !== 'textValue' && child.localName === 'body'
  );
  if (!found) throw new Error('no body');
  return found;
}

/** The body's blocks: paragraphs, tables, and controls, without the `w:sectPr`. */
const bodyBlocks = (part: OoxmlPart): OoxmlNode[] =>
  bodyOf(part).children.filter(
    (child) =>
      child.kind === 'paragraph' || child.kind === 'table' || child.kind === 'contentControl'
  );

function findKind(node: OoxmlNode, kind: OoxmlNode['kind']): OoxmlNode | null {
  if (node.kind === kind) return node;
  if (node.kind === 'textValue') return null;
  for (const child of node.children) {
    const found = findKind(child, kind);
    if (found) return found;
  }
  return null;
}

function firstOfKind(node: OoxmlNode, kind: OoxmlNode['kind']): OoxmlNode {
  const found = findKind(node, kind);
  if (!found) throw new Error(`no ${kind}`);
  return found;
}

function apply(part: OoxmlPart, op: TreeDocOp): OoxmlPart {
  expect(validateTreeOp(part, op)).toBeNull();
  const result = applyTreeOp(part, op);
  if (!result.ok) throw new Error(`op refused: ${result.reason}`);
  return result.part;
}

/** `validateTreeOp` and `applyTreeOp` both refuse `op` with `reason`. */
function expectRefused(part: OoxmlPart, op: TreeDocOp, reason: string): void {
  expect(validateTreeOp(part, op)).toBe(reason);
  const result = applyTreeOp(part, op);
  expect(result.ok).toBe(false);
  if (!result.ok) expect(result.reason).toBe(reason);
}

const wrap = (
  first: OoxmlNode,
  last: OoxmlNode,
  extra: Partial<Extract<TreeDocOp, { op: 'wrapBlocksInContentControl' }>> = {}
): TreeDocOp => ({
  op: 'wrapBlocksInContentControl',
  firstBlockId: first.id,
  lastBlockId: last.id,
  ...extra,
});

describe('wrapBlocksInContentControl', () => {
  test('wraps two paragraphs in one block-level rich text control with the tag', () => {
    const part = partOf(docx(p('Title') + p('Discount') + boldP('Applied') + p('Total')));
    const [title, second, third, total] = bodyBlocks(part);
    const before = [second, third].map((block) =>
      canonicalOoxmlFingerprint({ ...part, root: block! })
    );

    const wrapped = apply(part, wrap(second!, third!, { tag: 'dx:if:hasDiscount', alias: 'If' }));

    const blocks = bodyBlocks(wrapped);
    expect(blocks.map((block) => block.kind)).toEqual(['paragraph', 'contentControl', 'paragraph']);
    expect(blocks[0]!.id).toBe(title!.id);
    expect(blocks[2]!.id).toBe(total!.id);
    const control = blocks[1]!;
    expect(contentControlLevelOf(control)).toBe('block');
    const properties = contentControlPropertiesOf(control);
    expect(properties.tag).toBe('dx:if:hasDiscount');
    expect(properties.alias).toBe('If');
    expect(properties.type).toBe('richText');
    const held = contentControlContentNodeOf(control)!.children;
    // The same nodes, ids and all: the formatting and the text did not change.
    expect(held.map((block) => block.id)).toEqual([second!.id, third!.id]);
    expect(held.map(textOf)).toEqual(['Discount', 'Applied']);
    expect(held.map((block) => canonicalOoxmlFingerprint({ ...part, root: block }))).toEqual(
      before
    );
  });

  test('wraps a paragraph and the table after it in their order', () => {
    const part = partOf(docx(p('Caption') + tbl('Cell') + p('After')));
    const [caption, table] = bodyBlocks(part);

    const wrapped = apply(part, wrap(caption!, table!, { tag: 'dx:list:items' }));

    const control = bodyBlocks(wrapped)[0]!;
    expect(control.kind).toBe('contentControl');
    const held = contentControlContentNodeOf(control)!.children;
    expect(held.map((block) => block.kind)).toEqual(['paragraph', 'table']);
    expect(held.map((block) => block.id)).toEqual([caption!.id, table!.id]);
  });

  test('wraps one block and nests a wrap inside a block control', () => {
    const part = partOf(docx(sdt(p('One') + p('Two')) + p('After')));
    const outer = bodyBlocks(part)[0]!;
    const [one] = contentControlContentNodeOf(outer)!.children;

    const wrapped = apply(part, wrap(one!, one!, { tag: 'dx:field:x' }));

    const content = contentControlContentNodeOf(bodyBlocks(wrapped)[0]!)!.children;
    expect(content.map((block) => block.kind)).toEqual(['contentControl', 'paragraph']);
    expect(contentControlPropertiesOf(content[0]!).tag).toBe('dx:field:x');
  });

  test('refuses blocks that are not siblings with not-adjacent-siblings', () => {
    const part = partOf(docx(p('Body') + tbl('Cell') + p('After')));
    const [body, table] = bodyBlocks(part);
    const cellParagraph = firstOfKind(table!, 'paragraph');
    const before = canonicalOoxmlFingerprint(part);

    expectRefused(part, wrap(body!, cellParagraph), 'not-adjacent-siblings');
    expect(canonicalOoxmlFingerprint(part)).toBe(before);
  });

  test('refuses an end before the start, a row, and an unknown id', () => {
    const part = partOf(docx(p('A') + tbl('Cell') + p('B')));
    const [a, table, b] = bodyBlocks(part);
    expectRefused(part, wrap(b!, a!), 'invalid-range');
    expectRefused(part, wrap(firstOfKind(table!, 'tableRow'), table!), 'not-a-block');
    expectRefused(part, { ...wrap(a!, b!), lastBlockId: 'missing' }, 'unknown-block');
  });

  test('refuses a wrap inside a content-locked control with locked', () => {
    const part = partOf(docx(sdt(p('One') + p('Two'), '<w:lock w:val="sdtContentLocked"/>')));
    const [one, two] = contentControlContentNodeOf(bodyBlocks(part)[0]!)!.children;
    expect(validateTreeOp(part, wrap(one!, two!))).toBe('locked');
    const result = applyTreeOp(part, wrap(one!, two!));
    expect(result.ok).toBe(false);
  });

  test('refuses bad metadata', () => {
    const part = partOf(docx(p('A') + p('B')));
    const [a, b] = bodyBlocks(part);
    const asOp = (extra: object) => ({ ...wrap(a!, b!), ...extra }) as TreeDocOp;
    expect(validateTreeOp(part, asOp({ type: 'date' }))).toBe('invalidArgs');
    expect(validateTreeOp(part, asOp({ lock: 'nope' }))).toBe('invalidArgs');
    expect(validateTreeOp(part, asOp({ tag: 'a\u0000b' }))).toBe('invalid-property-value');
  });

  test('one undo step restores the exact tree', () => {
    const store = new TreeDocumentStore(docx(p('A') + p('B') + tbl('Cell') + p('C')), DOCUMENT);
    const [, b, table] = bodyBlocks(store.part);
    const original = canonicalOoxmlFingerprint(store.part);

    const result = store.transact((ctx) => {
      ctx.apply(wrap(b!, table!, { tag: 'dx:if:x' }));
    });
    expect(result.ok).toBe(true);
    expect(bodyBlocks(store.part).map((block) => block.kind)).toEqual([
      'paragraph',
      'contentControl',
      'paragraph',
    ]);
    expect(canonicalOoxmlFingerprint(store.part)).not.toBe(original);

    expect(store.undo()).not.toBeNull();
    expect(canonicalOoxmlFingerprint(store.part)).toBe(original);
  });
});
