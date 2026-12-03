// Wrapped controls round-trip (`report-template-designer` §1.5).

import { describe, expect, test } from 'bun:test';
import {
  contentControlContentNodeOf,
  contentControlLevelOf,
  contentControlPropertiesOf,
} from '../package/content-control-nodes.ts';
import { readOoxmlPackage, writeOoxmlPackage } from '../package/ooxml-package.ts';
import { canonicalOoxmlFingerprint, type OoxmlNode } from '../package/ooxml-tree.ts';
import {
  DOCUMENT,
  designWrapTemplate,
  findAll,
  savedWrapTemplate,
  textOf,
} from './fixtures/wrap-template.ts';

function reopen(bytes: Uint8Array) {
  const result = readOoxmlPackage(bytes);
  if (!result.ok) throw new Error(`reopen failed: ${result.reason}`);
  return result.package;
}

const controlTagged = (root: OoxmlNode, tag: string): OoxmlNode => {
  const found = findAll(root, 'contentControl').filter(
    (node) => contentControlPropertiesOf(node).tag === tag
  );
  expect(found).toHaveLength(1);
  return found[0]!;
};

/** The first-cell text of each row a control holds, a nested control as `[...]`. */
function bandShape(control: OoxmlNode): string[] {
  const content = contentControlContentNodeOf(control)!;
  return content.children.flatMap((child) => {
    if (child.kind === 'tableRow') return [textOf(findAll(child, 'tableCell')[0]!)];
    if (child.kind === 'contentControl') return [`[${bandShape(child).join(',')}]`];
    return [];
  });
}

describe('wrapped controls round-trip', () => {
  const saved = savedWrapTemplate();
  const reopened = reopen(saved);
  const root = reopened.parts.get(DOCUMENT)!.root;

  test('a row band saves and reopens as a row-level control with its tag, title, and rows', () => {
    const band = controlTagged(root, 'dx:list:dias');
    expect(contentControlLevelOf(band)).toBe('row');
    expect(contentControlPropertiesOf(band)).toMatchObject({
      type: 'richText',
      tag: 'dx:list:dias',
      alias: 'List dias',
    });
    expect(bandShape(band)).toEqual(['Day', '[Sale 1,Sale 2]', 'Day total', 'Note']);

    const nested = controlTagged(root, 'dx:list:vendas');
    expect(contentControlLevelOf(nested)).toBe('row');
    expect(contentControlPropertiesOf(nested).alias).toBe('List vendas');
    // The rows outside the band stay outside it.
    const table = findAll(root, 'table')[0]!;
    const direct = table.kind === 'textValue' ? [] : table.children;
    expect(
      direct
        .filter((child) => child.kind === 'tableRow')
        .map((row) => textOf(findAll(row, 'tableCell')[0]!))
    ).toEqual(['Header', 'Grand total']);
  });

  test('the block condition and the picture control keep their level, tag, and title', () => {
    const condition = controlTagged(root, 'dx:if:hasDiscount');
    expect(contentControlLevelOf(condition)).toBe('block');
    expect(contentControlPropertiesOf(condition).alias).toBe('If hasDiscount');
    expect(findAll(condition, 'paragraph').map(textOf)).toEqual([
      'A discount applies.',
      'It is shown only when hasDiscount is true.',
    ]);

    const image = controlTagged(root, 'dx:image:logo');
    expect(contentControlLevelOf(image)).toBe('inline');
    expect(contentControlPropertiesOf(image)).toMatchObject({
      type: 'picture',
      alias: 'Image logo',
    });
    expect(findAll(image, 'drawing')).toHaveLength(1);
    expect(reopened.partBytes.get('/word/media/image1.png')).toBeDefined();
  });

  test('every control has its own w:id, and the file’s own id 1 is not taken again', () => {
    const ids = findAll(root, 'contentControl').map((node) => contentControlPropertiesOf(node).id);
    expect(ids).toHaveLength(5);
    expect(ids.every((id) => typeof id === 'number')).toBe(true);
    expect(new Set(ids).size).toBe(ids.length);
    const company = controlTagged(root, 'dx:field:company');
    expect(contentControlPropertiesOf(company).id).toBe(1);
  });

  test('a save and reopen keeps the designed tree, and a second save changes nothing', () => {
    const designed = designWrapTemplate().currentPackage().parts.get(DOCUMENT)!;
    expect(canonicalOoxmlFingerprint(reopened.parts.get(DOCUMENT)!)).toBe(
      canonicalOoxmlFingerprint(designed)
    );
    const again = reopen(writeOoxmlPackage(reopened));
    expect(canonicalOoxmlFingerprint(again.parts.get(DOCUMENT)!)).toBe(
      canonicalOoxmlFingerprint(reopened.parts.get(DOCUMENT)!)
    );
  });
});
