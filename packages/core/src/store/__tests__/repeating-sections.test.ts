// Typed repeating section controls (`template-report-generation` task 1.2).
//
// The fixture comes from `scripts/create-repeating-section-fixtures.mjs`: a block-level section
// `items` with one item, and a row-level section `rows` whose one item wraps three table rows.

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { canonicalOoxmlFingerprint } from '../package/ooxml-tree.ts';
import { diffSemanticDigests, semanticDigest } from '../package/ooxml-digest.ts';
import {
  readOoxmlPackage,
  writeOoxmlPackage,
  type OoxmlPackage,
} from '../package/ooxml-package.ts';
import {
  contentControlLevelOf,
  contentControlPropertiesOf,
  contentControlsIn,
  repeatingSectionItemsOf,
  type ContentControlEntry,
} from '../package/content-control-nodes.ts';
import { collectContentControlsOracle } from '../../editor/content-controls.ts';

const FIXTURE = new URL('./fixtures/repeating-sections.docx', import.meta.url);
const DOCUMENT = '/word/document.xml';

function open(bytes: Uint8Array): OoxmlPackage {
  const result = readOoxmlPackage(bytes);
  if (!result.ok) throw new Error(`package read failed: ${result.reason}`);
  return result.package;
}

const pkg = open(new Uint8Array(readFileSync(FIXTURE)));
const part = pkg.parts.get(DOCUMENT)!;

function controlTagged(tag: string): ContentControlEntry {
  const entry = contentControlsIn(part.root).find(
    (candidate) => contentControlPropertiesOf(candidate.node).tag === tag
  );
  if (!entry) throw new Error(`no control tagged ${tag}`);
  return entry;
}

describe('repeating section controls', () => {
  test('a block-level section is typed, and its item is typed', () => {
    const section = controlTagged('items').node;
    expect(contentControlPropertiesOf(section).type).toBe('repeatingSection');
    expect(contentControlLevelOf(section)).toBe('block');
    const items = repeatingSectionItemsOf(section);
    expect(items).toHaveLength(1);
    expect(contentControlPropertiesOf(items[0]!).type).toBe('repeatingSectionItem');
    expect(contentControlPropertiesOf(items[0]!).id).toBe(1002);
  });

  test('the nested control in an item keeps its own type', () => {
    expect(contentControlPropertiesOf(controlTagged('itemName').node).type).toBe('plainText');
  });

  test('a row-level section is typed, and an item of three rows is one item', () => {
    const section = controlTagged('rows').node;
    expect(contentControlPropertiesOf(section).type).toBe('repeatingSection');
    expect(contentControlLevelOf(section)).toBe('row');
    const items = repeatingSectionItemsOf(section);
    expect(items).toHaveLength(1);
    expect(contentControlLevelOf(items[0]!)).toBe('row');
    const rows = items[0]!.children
      .flatMap((child) => (child.kind === 'contentControlContent' ? child.children : []))
      .filter((child) => child.kind === 'tableRow');
    expect(rows).toHaveLength(3);
  });

  test('a control that is not a repeating section has no items', () => {
    expect(repeatingSectionItemsOf(controlTagged('itemName').node)).toEqual([]);
  });

  test('the summary reports repeatingSection with its item count', () => {
    const summaries = collectContentControlsOracle(part);
    const byTag = (tag: string) => summaries.find((summary) => summary.tag === tag);
    expect(byTag('items')).toMatchObject({ controlType: 'repeatingSection', itemCount: 1 });
    expect(byTag('rows')).toMatchObject({ controlType: 'repeatingSection', itemCount: 1 });
    expect(byTag('itemName')?.itemCount).toBeUndefined();
  });

  test('both D9 oracles match the fixture after save and reopen', () => {
    const reopened = open(writeOoxmlPackage(pkg));
    const after = reopened.parts.get(DOCUMENT)!;
    expect(canonicalOoxmlFingerprint(after)).toBe(canonicalOoxmlFingerprint(part));
    expect(diffSemanticDigests(semanticDigest([part]), semanticDigest([after]))).toEqual([]);
  });
});
