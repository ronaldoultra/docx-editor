// A text edit keeps every other top-level block of the body by identity in the next revision
// (`report-designer-priorities` task 1.1, design D1). The template lane caches the markers of
// each top-level block in a `WeakMap` keyed by the block object, so this sharing is what lets a
// text edit walk one block again and not the whole body.

import { describe, expect, test } from 'bun:test';
import type { OoxmlPackage } from '../package/ooxml-package.ts';
import type { OoxmlNode } from '../package/ooxml-tree.ts';
import { TreePackageStore } from '../store/tree-package-store.ts';
import {
  DOCUMENT,
  designWrapTemplate,
  findAll,
  textOf,
  wrapTemplatePackage,
} from './fixtures/wrap-template.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

function bodyBlocks(pkg: OoxmlPackage): readonly OoxmlNode[] {
  const root = pkg.parts.get(DOCUMENT)!.root;
  const body = root.children.find(
    (child) => child.kind !== 'textValue' && child.namespaceUri === W && child.localName === 'body'
  );
  if (!body || body.kind === 'textValue') throw new Error('no w:body');
  return body.children;
}

function paragraphWith(store: TreePackageStore, text: string): OoxmlNode {
  const found = findAll(store.bodyStore().part.root, 'paragraph').find(
    (node) => textOf(node) === text
  );
  if (!found) throw new Error(`no paragraph "${text}"`);
  return found;
}

/** Type one character at the start of the paragraph, and give the packages around the edit. */
function typeInto(
  store: TreePackageStore,
  text: string
): { before: OoxmlPackage; after: OoxmlPackage } {
  const before = store.currentPackage();
  const paragraphId = paragraphWith(store, text).id;
  const result = store.transact({ kind: 'body' }, (ctx) => {
    ctx.apply({ op: 'insertText', paragraphId, offset: 0, text: 'x' });
  });
  if (!result.ok) throw new Error(`edit refused: ${result.reason}`);
  return { before, after: store.currentPackage() };
}

/** The indexes of the top-level blocks that are not the same object after the edit. */
function changedBlocks(before: OoxmlPackage, after: OoxmlPackage): number[] {
  const old = bodyBlocks(before);
  const now = bodyBlocks(after);
  expect(now.length).toBe(old.length);
  return now.flatMap((block, index) => (block === old[index] ? [] : [index]));
}

describe('top-level block identity after a text edit', () => {
  test('a body paragraph edit replaces only that paragraph', () => {
    const pkg = wrapTemplatePackage();
    const store = new TreePackageStore(pkg, pkg.parts.get(DOCUMENT)!);
    const { before, after } = typeInto(store, 'Sales report');

    expect(after).not.toBe(before);
    expect(changedBlocks(before, after)).toEqual([0]);
  });

  test('an edit in a nested row band replaces only its table', () => {
    const store = designWrapTemplate();
    const blocks = bodyBlocks(store.currentPackage());
    const tableIndex = blocks.findIndex((block) => block.kind === 'table');
    const { before, after } = typeInto(store, 'Sale 1');

    expect(changedBlocks(before, after)).toEqual([tableIndex]);
  });

  test('an edit in a block content control replaces only that control', () => {
    const store = designWrapTemplate();
    const blocks = bodyBlocks(store.currentPackage());
    const controlIndex = blocks.findIndex((block) => block.kind === 'contentControl');
    const { before, after } = typeInto(store, 'A discount applies.');

    expect(changedBlocks(before, after)).toEqual([controlIndex]);
  });

  test('the other parts keep their identity', () => {
    const store = designWrapTemplate();
    const { before, after } = typeInto(store, 'End of report.');

    for (const [name, part] of before.parts) {
      if (name === DOCUMENT) expect(after.parts.get(name)).not.toBe(part);
      else expect(after.parts.get(name)).toBe(part);
    }
  });
});
