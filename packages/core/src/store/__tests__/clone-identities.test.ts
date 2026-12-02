// Clone identity allocator (`template-report-generation` task 1.3).
//
// Clones the repeating section items of `repeating-sections.docx` 100 times and scans the
// package plus every clone for a duplicate identity.

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { readOoxmlPackage } from '../package/ooxml-package.ts';
import { createNodeIdAllocator, insertChildren, partIdentities } from '../package/ooxml-edit.ts';
import { W14_NAMESPACE_URI, WML_NAMESPACE_URI } from '../package/ooxml-shared.ts';
import type { OoxmlNode, OoxmlPart } from '../package/ooxml-tree.ts';
import {
  contentControlPropertiesOf,
  contentControlsIn,
  repeatingSectionItemsOf,
} from '../package/content-control-nodes.ts';
import { createCloneIdentityAllocator } from '../store/clone-identities.ts';

const FIXTURE = new URL('./fixtures/repeating-sections.docx', import.meta.url);

function documentPart(): OoxmlPart {
  const result = readOoxmlPackage(new Uint8Array(readFileSync(FIXTURE)));
  if (!result.ok) throw new Error(`package read failed: ${result.reason}`);
  return result.package.parts.get('/word/document.xml')!;
}

function sectionTagged(part: OoxmlPart, tag: string): OoxmlNode {
  const entry = contentControlsIn(part.root).find(
    (candidate) => contentControlPropertiesOf(candidate.node).tag === tag
  );
  if (!entry) throw new Error(`no control tagged ${tag}`);
  return entry.node;
}

interface Identities {
  readonly nodeIds: string[];
  readonly paraIds: string[];
  readonly textIds: string[];
  readonly controlIds: string[];
  readonly bookmarks: number;
}

function collect(nodes: readonly OoxmlNode[], into: Identities): void {
  const visit = (node: OoxmlNode, parentName: string): void => {
    into.nodeIds.push(node.id);
    if (node.kind === 'textValue') return;
    for (const attribute of node.attributes) {
      if (attribute.namespaceUri !== W14_NAMESPACE_URI) continue;
      if (attribute.localName === 'paraId') into.paraIds.push(attribute.value);
      if (attribute.localName === 'textId') into.textIds.push(attribute.value);
    }
    if (node.namespaceUri === WML_NAMESPACE_URI) {
      if (parentName === 'sdtPr' && node.localName === 'id') {
        into.controlIds.push(node.attributes.find((a) => a.localName === 'val')!.value);
      }
      if (node.localName === 'bookmarkStart' || node.localName === 'bookmarkEnd') {
        (into as { bookmarks: number }).bookmarks += 1;
      }
    }
    for (const child of node.children) visit(child, node.localName);
  };
  for (const node of nodes) visit(node, '');
}

const empty = (): Identities => ({
  nodeIds: [],
  paraIds: [],
  textIds: [],
  controlIds: [],
  bookmarks: 0,
});

const duplicates = (values: readonly string[]): string[] =>
  values.filter((value, index) => values.indexOf(value) !== index);

describe('clone identity allocator', () => {
  test('100 clones of each item leave no duplicate identity in the package', () => {
    const part = documentPart();
    const allocator = createCloneIdentityAllocator(part, createNodeIdAllocator(part, 'paste'));
    const items = [
      ...repeatingSectionItemsOf(sectionTagged(part, 'items')),
      ...repeatingSectionItemsOf(sectionTagged(part, 'rows')),
    ];
    expect(items).toHaveLength(2);

    const clones: OoxmlNode[] = [];
    for (let copy = 0; copy < 100; copy += 1) {
      const cloned = allocator.clone(items);
      expect(cloned).not.toBeNull();
      clones.push(...cloned!);
    }

    const source = empty();
    collect([part.root], source);
    const copies = empty();
    collect(clones, copies);
    expect(source.bookmarks).toBe(2);
    expect(copies.bookmarks).toBe(0);
    // Each block item holds 2 paragraphs and each row item 3 one-cell-paragraph rows (5 cells).
    expect(copies.paraIds).toHaveLength(100 * (2 + 5));
    // Each clone holds the item control, and the block item also the nested control.
    expect(copies.controlIds).toHaveLength(100 * 3);

    const all = empty();
    collect([part.root, ...clones], all);
    expect(duplicates(all.nodeIds)).toEqual([]);
    expect(duplicates(all.paraIds)).toEqual([]);
    expect(duplicates(all.controlIds)).toEqual([]);
    expect(copies.textIds).toEqual(copies.paraIds);
  });

  test('a clone keeps its content and its control types', () => {
    const part = documentPart();
    const allocator = createCloneIdentityAllocator(part, createNodeIdAllocator(part, 'paste'));
    const [item] = repeatingSectionItemsOf(sectionTagged(part, 'items'));
    const [copy] = allocator.clone([item!])!;
    expect(contentControlPropertiesOf(copy!).type).toBe('repeatingSectionItem');
    const nested = contentControlsIn(copy!).map((entry) => contentControlPropertiesOf(entry.node));
    expect(nested.map((properties) => properties.tag)).toContain('itemName');
    const text = (node: OoxmlNode): string =>
      node.kind === 'textValue' ? node.value : node.children.map(text).join('');
    expect(text(copy!)).toBe(text(item!));
  });

  test('a clone does not reuse an identity of another story part', () => {
    const part = documentPart();
    const other = documentPart();
    const allocator = createCloneIdentityAllocator(part, createNodeIdAllocator(part, 'paste'), [
      other.root,
    ]);
    const [item] = repeatingSectionItemsOf(sectionTagged(part, 'items'));
    const otherIds = empty();
    collect([other.root], otherIds);
    const copyIds = empty();
    collect(allocator.clone([item!])!, copyIds);
    for (const id of copyIds.paraIds) expect(otherIds.paraIds).not.toContain(id);
    for (const id of copyIds.controlIds) expect(otherIds.controlIds).not.toContain(id);
  });

  test('an allocator after an edit does not reuse an identity that the edit introduced', () => {
    const part = documentPart();
    // Read the identities of `part` now, so the edit below must add to them through the index.
    partIdentities(part);
    // A second copy of the package mints the same values that `part` would mint next.
    const other = documentPart();
    const [otherItem] = repeatingSectionItemsOf(sectionTagged(other, 'items'));
    const foreign = createCloneIdentityAllocator(
      other,
      createNodeIdAllocator(other, 'paste')
    ).clone([otherItem!])!;
    const body = part.root.children.find(
      (child) => child.kind !== 'textValue' && child.localName === 'body'
    )!;
    const edited = insertChildren(part, body.id, 0, foreign);
    if (!edited.ok) throw new Error(JSON.stringify(edited.issues));

    const [item] = repeatingSectionItemsOf(sectionTagged(edited.part, 'items'));
    const copies = createCloneIdentityAllocator(
      edited.part,
      createNodeIdAllocator(edited.part, 'paste')
    ).clone([item!])!;
    const all = empty();
    collect([edited.part.root, ...copies], all);
    expect(duplicates(all.paraIds)).toEqual([]);
    expect(duplicates(all.controlIds)).toEqual([]);
  });
});
