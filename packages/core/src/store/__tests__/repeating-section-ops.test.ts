// Repeating section ops (`template-report-generation` §1.4 and §1.5).
//
// The fixture comes from `scripts/create-repeating-section-fixtures.mjs`: a block-level section
// `items` with one item, and a row-level section `rows` whose one item wraps three table rows.

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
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
import { TreeDocumentStore } from '../store/tree-store.ts';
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

  test('a rich text control repeats its whole content', () => {
    // The row section without `w15:repeatingSection` is a rich text control around rows.
    const pkg = fixtureEdited((xml) =>
      xml.replace('<w:id w:val="1004"/><w15:repeatingSection/>', '<w:id w:val="1004"/>')
    );
    const before = pkg.parts.get(DOCUMENT)!;
    const after = apply(before, expand(before, 'rows', 4));
    const rows = tableRows(after).map(textOf);
    expect(rows).toHaveLength(1 + 4 * 3);
    expect(rows.slice(4, 7)).toEqual(rows.slice(1, 4));
    expect(duplicates(after)).toEqual([]);
  });
});

/** The fixture with `document.xml` rewritten by `edit`. */
function fixtureEdited(edit: (xml: string) => string): OoxmlPackage {
  const files = unzipSync(new Uint8Array(readFileSync(FIXTURE)));
  const xml = strFromU8(files['word/document.xml']!);
  const edited = edit(xml);
  if (edited === xml) throw new Error('the edit changed nothing');
  files['word/document.xml'] = strToU8(edited);
  return open(zipSync(files));
}

/** The fixture with extra `w:sdtPr` content after the `w:id` of control `id`. */
function fixtureWith(id: number, properties: string): OoxmlPackage {
  const marker = `<w:id w:val="${id}"/>`;
  return fixtureEdited((xml) => xml.replace(marker, marker + properties));
}

/** `xml` with the `nth` (from 1) occurrence of `find` replaced. */
function replaceNth(xml: string, find: string, nth: number, replacement: string): string {
  let at = -1;
  for (let count = 0; count < nth; count += 1) {
    at = xml.indexOf(find, at + 1);
    if (at < 0) throw new Error(`occurrence ${nth} of ${find} not found`);
  }
  return xml.slice(0, at) + replacement + xml.slice(at + find.length);
}

function firstParagraphId(node: OoxmlNode): string | null {
  if (node.kind === 'textValue') return null;
  if (node.kind === 'paragraph') return node.id;
  for (const child of node.children) {
    const found = firstParagraphId(child);
    if (found) return found;
  }
  return null;
}

const itemsOf = (part: OoxmlPart, tag: string) => repeatingSectionItemsOf(sectionTagged(part, tag));

/** Prefix the first paragraph of item `index` of section `tag` with `text`. */
function markItem(part: OoxmlPart, tag: string, index: number, text: string): OoxmlPart {
  const paragraphId = firstParagraphId(itemsOf(part, tag)[index]!);
  if (!paragraphId) throw new Error('no paragraph in the item');
  return apply(part, { op: 'insertText', paragraphId, offset: 0, text });
}

const refusal = (part: OoxmlPart, op: TreeDocOp): string => {
  const result = applyTreeOp(part, op);
  return result.ok ? 'applied' : result.reason;
};

describe('addRepeatingSectionItem and removeRepeatingSectionItem', () => {
  /** The block section with two items; the second item's text starts with "Second ". */
  function twoItems(): OoxmlPart {
    const before = fixture().parts.get(DOCUMENT)!;
    return markItem(apply(before, expand(before, 'items', 2)), 'items', 1, 'Second ');
  }

  test('adds an item at the end as a copy of the last item', () => {
    const part = twoItems();
    const sectionId = sectionTagged(part, 'items').id;
    const after = apply(part, { op: 'addRepeatingSectionItem', controlId: sectionId });
    const items = itemsOf(after, 'items');
    expect(items).toHaveLength(3);
    expect(textOf(items[2]!)).toBe(textOf(items[1]!));
    expect(textOf(items[2]!).startsWith('Second ')).toBe(true);
    expect(duplicates(after)).toEqual([]);
  });

  test('adds an item at an index as a copy of the item before it', () => {
    const part = twoItems();
    const sectionId = sectionTagged(part, 'items').id;
    const [first, second] = itemsOf(part, 'items').map(textOf);

    const atOne = apply(part, { op: 'addRepeatingSectionItem', controlId: sectionId, index: 1 });
    expect(itemsOf(atOne, 'items').map(textOf)).toEqual([first, first, second]);

    const atTwo = apply(part, { op: 'addRepeatingSectionItem', controlId: sectionId, index: 2 });
    expect(itemsOf(atTwo, 'items').map(textOf)).toEqual([first, second, second]);

    // Index 0 copies the first item and puts the copy in front of it.
    const original = itemsOf(part, 'items')[0]!;
    const atZero = apply(part, { op: 'addRepeatingSectionItem', controlId: sectionId, index: 0 });
    const zeroItems = itemsOf(atZero, 'items');
    expect(zeroItems.map(textOf)).toEqual([first, first, second]);
    expect(zeroItems[1]).toBe(original);
  });

  test('adds a three-row item as three rows', () => {
    const before = fixture().parts.get(DOCUMENT)!;
    const sectionId = sectionTagged(before, 'rows').id;
    const after = apply(before, { op: 'addRepeatingSectionItem', controlId: sectionId });
    expect(tableRows(after)).toHaveLength(1 + 2 * 3);
    expect(duplicates(after)).toEqual([]);
  });

  test('removes the item at an index', () => {
    const part = twoItems();
    const sectionId = sectionTagged(part, 'items').id;
    const three = apply(part, { op: 'addRepeatingSectionItem', controlId: sectionId });
    const marked = markItem(three, 'items', 2, 'Third ');
    const [first, , third] = itemsOf(marked, 'items').map(textOf);
    const after = apply(marked, {
      op: 'removeRepeatingSectionItem',
      controlId: sectionId,
      index: 1,
    });
    expect(itemsOf(after, 'items').map(textOf)).toEqual([first, third]);
  });

  test('refuses an index outside the item range, and the last item', () => {
    const part = twoItems();
    const controlId = sectionTagged(part, 'items').id;
    for (const index of [5, 2, -1, 0.5]) {
      expect(refusal(part, { op: 'removeRepeatingSectionItem', controlId, index })).toBe(
        'invalidArgs'
      );
    }
    for (const index of [3, -1, 0.5]) {
      expect(refusal(part, { op: 'addRepeatingSectionItem', controlId, index })).toBe(
        'invalidArgs'
      );
    }
    const single = fixture().parts.get(DOCUMENT)!;
    const singleId = sectionTagged(single, 'items').id;
    expect(
      refusal(single, { op: 'removeRepeatingSectionItem', controlId: singleId, index: 0 })
    ).toBe('invalidArgs');
  });

  test('one undo step restores the items before an add and before a remove', () => {
    const store = new TreeDocumentStore(fixture(), DOCUMENT);
    const controlId = sectionTagged(store.part, 'items').id;
    const original = canonicalOoxmlFingerprint(store.part);

    const added = store.transact((ctx) => {
      ctx.apply({ op: 'addRepeatingSectionItem', controlId });
    });
    expect(added.ok).toBe(true);
    expect(itemsOf(store.part, 'items')).toHaveLength(2);
    const afterAdd = canonicalOoxmlFingerprint(store.part);

    const removed = store.transact((ctx) => {
      ctx.apply({ op: 'removeRepeatingSectionItem', controlId, index: 0 });
    });
    expect(removed.ok).toBe(true);
    expect(itemsOf(store.part, 'items')).toHaveLength(1);

    expect(store.undo()).not.toBeNull();
    expect(canonicalOoxmlFingerprint(store.part)).toBe(afterAdd);
    expect(store.undo()).not.toBeNull();
    expect(canonicalOoxmlFingerprint(store.part)).toBe(original);
  });

  test('a contentLocked section refuses the ops with locked and does not change', () => {
    const store = new TreeDocumentStore(
      fixtureWith(1004, '<w:lock w:val="contentLocked"/>'),
      DOCUMENT
    );
    const controlId = sectionTagged(store.part, 'rows').id;
    const before = canonicalOoxmlFingerprint(store.part);
    const ops: TreeDocOp[] = [
      { op: 'addRepeatingSectionItem', controlId },
      { op: 'removeRepeatingSectionItem', controlId, index: 0 },
      { op: 'expandRepeatingSection', controlId, count: 3 },
    ];
    for (const op of ops) {
      expect(validateTreeOp(store.part, op)).toBe('locked');
      expect(refusal(store.part, op)).toBe('locked');
      const result = store.transact((ctx) => {
        ctx.apply(op);
      });
      expect(result.ok).toBe(false);
    }
    expect(canonicalOoxmlFingerprint(store.part)).toBe(before);
  });

  test('a locked item refuses its removal', () => {
    const part = fixtureWith(1002, '<w:lock w:val="sdtLocked"/>').parts.get(DOCUMENT)!;
    // Expansion may remove items, so the lock gate refuses it here; an add removes nothing.
    expect(refusal(part, expand(part, 'items', 2))).toBe('locked');
    const controlId = sectionTagged(part, 'items').id;
    const two = apply(part, { op: 'addRepeatingSectionItem', controlId });
    expect(refusal(two, { op: 'removeRepeatingSectionItem', controlId, index: 0 })).toBe('locked');
  });
});

describe('content a clone cannot copy safely', () => {
  const BOOKMARK_END = '<w:bookmarkEnd w:id="0"/>';
  const NARROW_CELL = '<w:tcW w:w="3120" w:type="dxa"/></w:tcPr>';
  const WIDE_CELL = '<w:gridSpan w:val="3"/></w:tcPr>';
  const SECTION_END = '</w:sdtContent></w:sdt></w:sdtContent></w:sdt></w:tbl>';

  /** Every clone op on section `tag` refuses with `unsupported`, and nothing changes. */
  function expectRefused(pkg: OoxmlPackage, tag: string): void {
    const store = new TreeDocumentStore(pkg, DOCUMENT);
    const controlId = sectionTagged(store.part, tag).id;
    const before = canonicalOoxmlFingerprint(store.part);
    const ops: TreeDocOp[] = [
      { op: 'addRepeatingSectionItem', controlId },
      { op: 'addRepeatingSectionItem', controlId, index: 0 },
      { op: 'expandRepeatingSection', controlId, count: 3 },
    ];
    for (const op of ops) {
      expect(refusal(store.part, op)).toBe('unsupported');
      expect(store.transact((ctx) => void ctx.apply(op)).ok).toBe(false);
    }
    expect(canonicalOoxmlFingerprint(store.part)).toBe(before);
    // Expanding to one item clones nothing, so it stays allowed.
    expect(refusal(store.part, { op: 'expandRepeatingSection', controlId, count: 1 })).toBe(
      'applied'
    );
  }

  test('an item with a footnote or an endnote reference', () => {
    for (const kind of ['footnote', 'endnote']) {
      const reference = `<w:r><w:${kind}Reference w:id="1"/></w:r>`;
      expectRefused(
        fixtureEdited((xml) => xml.replace(BOOKMARK_END, BOOKMARK_END + reference)),
        'items'
      );
    }
  });

  test('an item with a comment range and reference', () => {
    const comment =
      '<w:commentRangeStart w:id="0"/>' +
      BOOKMARK_END +
      '<w:commentRangeEnd w:id="0"/><w:r><w:commentReference w:id="0"/></w:r>';
    expectRefused(
      fixtureEdited((xml) => xml.replace(BOOKMARK_END, comment)),
      'items'
    );
  });

  test('a row item whose first row continues a merge from the row above', () => {
    const pkg = fixtureEdited((xml) => {
      // The header row's first cell starts the merge; the item's first row (cell 4) continues it.
      const started = replaceNth(
        xml,
        NARROW_CELL,
        1,
        '<w:tcW w:w="3120" w:type="dxa"/><w:vMerge w:val="restart"/></w:tcPr>'
      );
      return replaceNth(
        started,
        NARROW_CELL,
        4,
        '<w:tcW w:w="3120" w:type="dxa"/><w:vMerge/></w:tcPr>'
      );
    });
    expectRefused(pkg, 'rows');
  });

  test('a row item whose last row starts a merge that continues below it', () => {
    const below =
      '<w:tr><w:tc><w:tcPr><w:tcW w:w="9360" w:type="dxa"/><w:gridSpan w:val="3"/>' +
      '<w:vMerge/></w:tcPr><w:p><w:r><w:t>Below</w:t></w:r></w:p></w:tc></w:tr>';
    const pkg = fixtureEdited((xml) => {
      const started = replaceNth(
        xml,
        WIDE_CELL,
        2,
        '<w:gridSpan w:val="3"/><w:vMerge w:val="restart"/></w:tcPr>'
      );
      return started.replace(SECTION_END, SECTION_END.replace('</w:tbl>', below + '</w:tbl>'));
    });
    expectRefused(pkg, 'rows');
  });

  test('a merge that starts and ends inside the item clones', () => {
    const pkg = fixtureEdited((xml) => {
      const started = replaceNth(
        xml,
        WIDE_CELL,
        1,
        '<w:gridSpan w:val="3"/><w:vMerge w:val="restart"/></w:tcPr>'
      );
      // The first wide cell now carries the merge start, so the next match is the second row.
      return replaceNth(started, WIDE_CELL, 1, '<w:gridSpan w:val="3"/><w:vMerge/></w:tcPr>');
    });
    const part = pkg.parts.get(DOCUMENT)!;
    const after = apply(part, expand(part, 'rows', 3));
    expect(tableRows(after)).toHaveLength(1 + 3 * 3);
  });
});
