// `insertContentControl` with a caller's `placeholder`: the prompt of an empty control.

import { describe, expect, test } from 'bun:test';
import { strToU8, zipSync } from 'fflate';
import { contentControlPropertiesOf } from '../package/content-control-nodes.ts';
import { readOoxmlPackage, type OoxmlPackage } from '../package/ooxml-package.ts';
import {
  canonicalOoxmlFingerprint,
  type OoxmlNode,
  type OoxmlPart,
} from '../package/ooxml-tree.ts';
import { applyTreeOp } from '../store/tree-ops.ts';
import { validateTreeOp } from '../store/tree-op-validate.ts';
import type { TreeDocOp } from '../store/tree-op-types.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const DOCUMENT = '/word/document.xml';

function docx(body: string): OoxmlPackage {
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
    'word/document.xml': `<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr/></w:body></w:document>`,
  };
  const entries: Record<string, Uint8Array> = {};
  for (const [name, xml] of Object.entries(files)) entries[name] = strToU8(xml);
  const result = readOoxmlPackage(zipSync(entries));
  if (!result.ok) throw new Error(`package read failed: ${result.reason}`);
  return result.package;
}

function findAll(node: OoxmlNode, kind: OoxmlNode['kind'], found: OoxmlNode[] = []): OoxmlNode[] {
  if (node.kind === kind) found.push(node);
  if (node.kind !== 'textValue') for (const child of node.children) findAll(child, kind, found);
  return found;
}

function textOf(node: OoxmlNode): string {
  if (node.kind === 'textValue') return node.value;
  return node.children.map(textOf).join('');
}

const part = (): OoxmlPart =>
  docx('<w:p><w:r><w:t xml:space="preserve">Empresa: </w:t></w:r></w:p>').parts.get(DOCUMENT)!;

const insert = (target: OoxmlPart, placeholder: string, end = 9): TreeDocOp => ({
  op: 'insertContentControl',
  paragraphId: findAll(target.root, 'paragraph')[0]!.id,
  start: 9,
  end,
  type: 'plainText',
  tag: 'dx:field:empresa',
  placeholder,
});

describe('insertContentControl with a placeholder', () => {
  test('an empty control shows the caller prompt, not the Word prompt', () => {
    const source = part();
    const result = applyTreeOp(source, insert(source, 'empresa'));
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    const control = findAll(result.part.root, 'contentControl')[0]!;
    expect(textOf(control)).toBe('empresa');
    expect(contentControlPropertiesOf(control).showingPlaceholder).toBe(true);
  });

  test('a wrapper ignores the placeholder and keeps its text', () => {
    const source = part();
    const result = applyTreeOp(source, { ...insert(source, 'empresa', 7), start: 0 });
    expect(result.ok).toBe(true);
    if (!result.ok) return;
    expect(textOf(findAll(result.part.root, 'contentControl')[0]!)).toBe('Empresa');
  });

  test('an empty, multi-line, or control-character prompt is refused', () => {
    const source = part();
    const before = canonicalOoxmlFingerprint(source);
    for (const prompt of ['', 'a\nb', 'a\tb', '\u0000']) {
      expect(validateTreeOp(source, insert(source, prompt))).toBe('invalid-property-value');
    }
    expect(canonicalOoxmlFingerprint(source)).toBe(before);
  });
});
