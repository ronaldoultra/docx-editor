// `insertContentControl` with the type `picture` (`report-template-designer` §1.3).

import { describe, expect, test } from 'bun:test';
import { strToU8, zipSync } from 'fflate';
import {
  contentControlContentNodeOf,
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
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const DOCUMENT = '/word/document.xml';

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const picture = (name: string) =>
  '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
  `<wp:extent cx="914400" cy="457200"/><wp:docPr id="1" name="${name}"/>` +
  `<a:graphic><a:graphicData uri="${PIC}"><pic:pic><pic:nvPicPr>` +
  `<pic:cNvPr id="0" name="${name}.png"/><pic:cNvPicPr/></pic:nvPicPr>` +
  '<pic:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
  '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="914400" cy="457200"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData>' +
  '</a:graphic></wp:inline></w:drawing></w:r>';

/** One body paragraph: `Logo: `, the picture at offset 6, then ` end`. */
const PARAGRAPH = `<w:p>${run('Logo: ')}${picture('logo')}${run(' end')}</w:p>`;
const PNG = new Uint8Array([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a]);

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
      `<Relationship Id="rId2" Type="${R}/image" Target="media/image1.png"/>` +
      '</Relationships>',
    'word/document.xml':
      `<w:document xmlns:w="${W}" xmlns:r="${R}" xmlns:wp="${WP}" xmlns:a="${A}" ` +
      `xmlns:pic="${PIC}"><w:body>${body}<w:sectPr/></w:body></w:document>`,
  };
  const entries: Record<string, Uint8Array> = { 'word/media/image1.png': PNG };
  for (const [name, xml] of Object.entries(files)) entries[name] = strToU8(xml);
  const result = readOoxmlPackage(zipSync(entries));
  if (!result.ok) throw new Error(`package read failed: ${result.reason}`);
  return result.package;
}

const partOf = (pkg: OoxmlPackage): OoxmlPart => pkg.parts.get(DOCUMENT)!;

function findAll(node: OoxmlNode, kind: OoxmlNode['kind'], found: OoxmlNode[] = []): OoxmlNode[] {
  if (node.kind === kind) found.push(node);
  if (node.kind !== 'textValue') for (const child of node.children) findAll(child, kind, found);
  return found;
}

const firstParagraph = (part: OoxmlPart): OoxmlNode => findAll(part.root, 'paragraph')[0]!;
const drawingOf = (part: OoxmlPart): OoxmlNode => findAll(part.root, 'drawing')[0]!;

const insertPicture = (part: OoxmlPart, start: number, end: number): TreeDocOp => ({
  op: 'insertContentControl',
  paragraphId: firstParagraph(part).id,
  start,
  end,
  type: 'picture',
  tag: 'dx:image:logo',
});

/** `validateTreeOp` and `applyTreeOp` both refuse `op` with `invalidArgs`; nothing changes. */
function expectInvalidArgs(part: OoxmlPart, op: TreeDocOp): void {
  const before = canonicalOoxmlFingerprint(part);
  expect(validateTreeOp(part, op)).toBe('invalidArgs');
  const result = applyTreeOp(part, op);
  expect(result.ok).toBe(false);
  if (!result.ok) expect(result.reason).toBe('invalidArgs');
  expect(canonicalOoxmlFingerprint(part)).toBe(before);
}

describe('insertContentControl with the type picture', () => {
  test('wraps an inline picture in a picture control with the tag', () => {
    const pkg = docx(PARAGRAPH);
    const part = partOf(pkg);
    const drawing = drawingOf(part);
    const drawingBefore = canonicalOoxmlFingerprint({ ...part, root: drawing });

    const op = insertPicture(part, 6, 7);
    expect(validateTreeOp(part, op)).toBeNull();
    const result = applyTreeOp(part, op);
    if (!result.ok) throw new Error(`op refused: ${result.reason}`);

    const paragraph = firstParagraph(result.part);
    const controls = paragraph.kind === 'textValue' ? [] : paragraph.children;
    const control = controls.find((child) => child.kind === 'contentControl')!;
    expect(control).toBeDefined();
    const properties = contentControlPropertiesOf(control);
    expect(properties.type).toBe('picture');
    expect(properties.tag).toBe('dx:image:logo');
    // The same drawing node, unchanged, is the only content of the control.
    const held = findAll(contentControlContentNodeOf(control)!, 'drawing');
    expect(held.map((node) => node.id)).toEqual([drawing.id]);
    expect(canonicalOoxmlFingerprint({ ...result.part, root: held[0]! })).toBe(drawingBefore);
    expect(findAll(contentControlContentNodeOf(control)!, 'textValue')).toEqual([]);
    // The text on both sides stays outside the control.
    expect(findAll(result.part.root, 'drawing')).toHaveLength(1);
  });

  test('keeps the image part, and one undo step restores the exact tree', () => {
    const pkg = docx(PARAGRAPH);
    const store = new TreeDocumentStore(pkg, DOCUMENT);
    const original = canonicalOoxmlFingerprint(store.part);

    const result = store.transact((ctx) => {
      ctx.apply(insertPicture(store.part, 6, 7));
    });
    expect(result.ok).toBe(true);
    expect(findAll(store.part.root, 'contentControl')).toHaveLength(1);
    // The picture still points at the same image part, whose bytes did not change.
    expect(store.package.partBytes.get('/word/media/image1.png')).toEqual(PNG);
    expect(store.package.relationships).toBe(pkg.relationships);
    const embeds: string[] = [];
    const visit = (node: OoxmlNode): void => {
      if (node.kind === 'textValue') return;
      if (node.localName === 'blip') {
        for (const attribute of node.attributes) {
          if (attribute.localName === 'embed') embeds.push(attribute.value);
        }
      }
      node.children.forEach(visit);
    };
    visit(store.part.root);
    expect(embeds).toEqual(['rId2']);

    expect(store.undo()).not.toBeNull();
    expect(canonicalOoxmlFingerprint(store.part)).toBe(original);
  });

  test('refuses a range with the picture and two characters of text with invalidArgs', () => {
    const part = partOf(docx(PARAGRAPH));
    expectInvalidArgs(part, insertPicture(part, 5, 8));
  });

  test('refuses a caret, text alone, and a range past the picture with invalidArgs', () => {
    const part = partOf(docx(PARAGRAPH));
    expectInvalidArgs(part, insertPicture(part, 6, 6));
    expectInvalidArgs(part, insertPicture(part, 0, 1));
    expectInvalidArgs(part, insertPicture(part, 7, 8));
  });

  test('refuses two pictures with invalidArgs', () => {
    const part = partOf(docx(`<w:p>${picture('a')}${picture('b')}</w:p>`));
    expectInvalidArgs(part, insertPicture(part, 0, 2));
    expect(validateTreeOp(part, insertPicture(part, 1, 2))).toBeNull();
  });
});
