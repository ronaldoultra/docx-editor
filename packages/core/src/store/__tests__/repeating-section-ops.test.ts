// Repeating section ops (`template-report-generation` §1.4).
//
// The fixture comes from `scripts/create-repeating-section-fixtures.mjs`: a block-level section
// `items` with one item, and a row-level section `rows` whose one item wraps three table rows.

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { canonicalOoxmlFingerprint } from '../package/ooxml-tree.ts';
import { diffSemanticDigests, semanticDigest } from '../package/ooxml-digest.ts';
import {
  readOoxmlPackage,
  withPart,
  writeOoxmlPackage,
  type OoxmlPackage,
} from '../package/ooxml-package.ts';
import type { OoxmlNode, OoxmlPart } from '../package/ooxml-tree.ts';
import {
  contentControlPropertiesOf,
  contentControlsIn,
  flattenContentControls,
  repeatingSectionItemsOf,
} from '../package/content-control-nodes.ts';
import { W14_NAMESPACE_URI } from '../package/ooxml-shared.ts';
import { applyTreeOp } from '../store/tree-ops.ts';
import { validateTreeOp } from '../store/tree-op-validate.ts';
import type { TreeDocOp } from '../store/tree-op-types.ts';

const FIXTURE = new URL('./fixtures/repeating-sections.docx', import.meta.url);
const DOCUMENT = '/word/document.xml';

function open(bytes: Uint8Array): OoxmlPackage {
  const result = readOoxmlPackage(bytes);
  if (!result.ok) throw new Error(`package read failed: ${result.reason}`);
  return result.package;
}

const fixture = (): OoxmlPackage => open(new Uint8Array(readFileSync(FIXTURE)));

function sectionTagged(part: OoxmlPart, tag: string): OoxmlNode {
  const entry = contentControlsIn(part.root).find(
    (candidate) => contentControlPropertiesOf(candidate.node).tag === tag
  );
  if (!entry) throw new Error(`no control tagged ${tag}`);
  return entry.node;
}

function apply(part: OoxmlPart, op: TreeDocOp): OoxmlPart {
  const result = applyTreeOp(part, op);
  if (!result.ok) throw new Error(`op refused: ${result.reason}`);
  return result.part;
}

const expand = (part: OoxmlPart, tag: string, count: number): TreeDocOp => ({
  op: 'expandRepeatingSection',
  controlId: sectionTagged(part, tag).id,
  count,
});

const textOf = (node: OoxmlNode): string =>
  node.kind === 'textValue' ? node.value : node.children.map(textOf).join('');

/** The rows of the fixture's only table, with row-level controls flattened away. */
function tableRows(part: OoxmlPart): OoxmlNode[] {
  const found: OoxmlNode[] = [];
  const visit = (node: OoxmlNode): void => {
    if (node.kind === 'textValue') return;
    if (node.kind === 'table') {
      for (const child of flattenContentControls(node.children)) {
        if (child.kind === 'tableRow') found.push(child);
      }
      return;
    }
    for (const child of node.children) visit(child);
  };
  visit(part.root);
  return found;
}

function duplicates(part: OoxmlPart): string[] {
  const nodeIds: string[] = [];
  const paraIds: string[] = [];
  const controlIds: string[] = [];
  const visit = (node: OoxmlNode, parent: string): void => {
    nodeIds.push(node.id);
    if (node.kind === 'textValue') return;
    for (const attribute of node.attributes) {
      if (attribute.namespaceUri === W14_NAMESPACE_URI && attribute.localName === 'paraId') {
        paraIds.push(attribute.value);
      }
    }
    if (parent === 'sdtPr' && node.localName === 'id') {
      controlIds.push(node.attributes.find((a) => a.localName === 'val')!.value);
    }
    for (const child of node.children) visit(child, node.localName);
  };
  visit(part.root, '');
  return [nodeIds, paraIds, controlIds].flatMap((values) =>
    values.filter((value, index) => values.indexOf(value) !== index)
  );
}

describe('expandRepeatingSection', () => {
  test('expands a row section to 50 items in one op', () => {
    const pkg = fixture();
    const before = pkg.parts.get(DOCUMENT)!;
    const after = apply(before, expand(before, 'rows', 50));

    expect(repeatingSectionItemsOf(sectionTagged(after, 'rows'))).toHaveLength(50);
    // The header row, then three rows for each of the 50 items.
    const rows = tableRows(after);
    expect(rows).toHaveLength(1 + 50 * 3);
    expect(duplicates(after)).toEqual([]);

    // The expanded part saves and reopens with both oracles stable.
    const saved = withPart(pkg, after);
    const reopened = open(writeOoxmlPackage(saved)).parts.get(DOCUMENT)!;
    expect(canonicalOoxmlFingerprint(reopened)).toBe(canonicalOoxmlFingerprint(after));
    expect(diffSemanticDigests(semanticDigest([after]), semanticDigest([reopened]))).toEqual([]);
  });

  test('a three-row item clones as three rows in their order', () => {
    const before = fixture().parts.get(DOCUMENT)!;
    const after = apply(before, expand(before, 'rows', 2));
    const rows = tableRows(after).map(textOf);
    expect(rows).toEqual([
      'OrderDateTotal',
      'Order 12026-12-01100.00',
      'Customer: Fictional Customer Ltd.',
      'Note: first line of the order note.',
      'Order 12026-12-01100.00',
      'Customer: Fictional Customer Ltd.',
      'Note: first line of the order note.',
    ]);
  });

  test('expands a block section, keeps the prototype, and drops bookmarks in clones', () => {
    const before = fixture().parts.get(DOCUMENT)!;
    const prototype = repeatingSectionItemsOf(sectionTagged(before, 'items'))[0]!;
    const after = apply(before, expand(before, 'items', 3));
    const items = repeatingSectionItemsOf(sectionTagged(after, 'items'));
    expect(items).toHaveLength(3);
    expect(items[0]).toBe(prototype);
    expect(items.map(textOf)).toEqual(Array(3).fill(textOf(prototype)));
    const bookmarks = (node: OoxmlNode): number =>
      node.kind === 'textValue'
        ? 0
        : (node.localName === 'bookmarkStart' ? 1 : 0) +
          node.children.reduce((sum, child) => sum + bookmarks(child), 0);
    expect(items.map(bookmarks)).toEqual([1, 0, 0]);
    expect(duplicates(after)).toEqual([]);
  });

  test('a lower count removes the items after the prototype', () => {
    const before = fixture().parts.get(DOCUMENT)!;
    const five = apply(before, expand(before, 'items', 5));
    const two = apply(five, expand(five, 'items', 2));
    expect(repeatingSectionItemsOf(sectionTagged(two, 'items'))).toHaveLength(2);
    const one = apply(two, expand(two, 'rows', 1));
    expect(tableRows(one)).toHaveLength(4);
  });

  test('refuses a bad count and a control that is not a repeating section', () => {
    const part = fixture().parts.get(DOCUMENT)!;
    for (const count of [0, -1, 1.5, Number.NaN, 10_001]) {
      expect(validateTreeOp(part, expand(part, 'rows', count))).toBe('invalidArgs');
      const result = applyTreeOp(part, expand(part, 'rows', count));
      expect(result.ok ? 'applied' : result.reason).toBe('invalidArgs');
    }
    const name = expand(part, 'itemName', 2);
    expect(validateTreeOp(part, name)).toBe('typeMismatch');
    const item = repeatingSectionItemsOf(sectionTagged(part, 'items'))[0]!;
    const onItem: TreeDocOp = { op: 'expandRepeatingSection', controlId: item.id, count: 2 };
    expect(validateTreeOp(part, onItem)).toBe('typeMismatch');
    const unknown: TreeDocOp = { op: 'expandRepeatingSection', controlId: 'missing', count: 2 };
    expect(validateTreeOp(part, unknown)).toBe('unknown-control');
  });
});
