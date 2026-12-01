// Full-vs-incremental differential over header edits (scoped-header-footer-editing task 9.4).
//
// The production path: a `TreePackageStore` holds the package, `headlessViewOfStore` exposes
// it, `createDocumentFurnitureSource` lays the furniture out, and `layoutDocumentView` lays the
// document out with one long-lived session and paragraph cache. A header edit goes through
// `TreePackageStore.transact` on the `headerFooter` scope, exactly as the editor sends it.
//
// After each edit, the incremental pass (same session, cache and furniture source) must equal
// a clean pass (new session, cache and furniture source) over the same tree. An edit that
// changes the header's flow height moves the body on every page that shows that header, so a
// stale flow checkpoint or a stale furniture cache shows up as a difference here.

import { describe, expect, test } from 'bun:test';
import { readOoxmlPackage } from '../../store/package/ooxml-package.ts';
import type { OoxmlNode, OoxmlPart } from '../../store/package/ooxml-tree.ts';
import { normalizeParagraphIdentity } from '../../store/package/para-id.ts';
import { headlessViewOfStore } from '../../store/headless-document-view.ts';
import { TreePackageStore } from '../../store/store/tree-package-store.ts';
import type { TreeDocOp } from '../../store/store/tree-ops.ts';
import { createDocumentFurnitureSource } from '../document-furniture-source.ts';
import { createDocumentLinkProjectors } from '../document-link-projector.ts';
import { layoutDocumentView } from '../document-layout-coordinator.ts';
import { createParagraphLayoutCache } from '../layout-cache.ts';
import { createLayoutSession } from '../layout-session.ts';
import type { PendingLine } from '../pending-line.ts';
import type { SemanticLayout } from '../semantic-records.ts';
import { fixtureBytes, measurer, storyText } from './support/furniture-pages.ts';

const PRODUCER = 'hf-differential';

function openStore(name: string): TreePackageStore {
  const loaded = readOoxmlPackage(fixtureBytes(name));
  if (!loaded.ok) throw new Error(loaded.reason);
  const main = loaded.package.parts.get(loaded.package.mainDocumentPart)!;
  return new TreePackageStore(loaded.package, normalizeParagraphIdentity(main));
}

/** One layout pipeline: a view, a session, a cache and a furniture source that live together. */
function pipeline(store: TreePackageStore) {
  const view = headlessViewOfStore(store);
  const cache = createParagraphLayoutCache<readonly PendingLine[]>();
  const session = createLayoutSession();
  const linkProjectors = createDocumentLinkProjectors(view);
  const furniture = createDocumentFurnitureSource({
    view,
    measurer,
    producer: PRODUCER,
    cache,
    linkProjectors,
  });
  let revision = 0;
  return (): SemanticLayout =>
    layoutDocumentView({
      view,
      revision: ++revision,
      measurer,
      cache,
      session,
      producer: PRODUCER,
      furniture,
      linkProjectors,
    });
}

/** Everything a reader sees on the pages, without revision stamps. */
function shapeOf(layout: SemanticLayout): string {
  const story = (record: SemanticLayout['pages'][number]['header']) =>
    record && {
      partName: record.partName,
      variant: record.variant,
      box: record.box,
      text: storyText(record),
    };
  return JSON.stringify(
    layout.pages.map((page) => ({
      index: page.index,
      box: page.box,
      contentBox: page.contentBox,
      header: story(page.header),
      footer: story(page.footer),
      fragments: page.fragments.map((fragment) => ({
        id: fragment.id,
        kind: fragment.kind,
        box: fragment.box,
        lines:
          fragment.kind === 'paragraph'
            ? (fragment.lines ?? []).map((line) => ({
                box: line.box,
                spans: line.spans.map((span) => [span.text, span.box]),
              }))
            : undefined,
      })),
    }))
  );
}

function paragraphIds(part: OoxmlPart): string[] {
  const ids: string[] = [];
  const walk = (node: OoxmlNode) => {
    if (node.kind === 'textValue') return;
    if (node.kind === 'paragraph') ids.push(node.id);
    for (const child of node.children) walk(child);
  };
  walk(part.root);
  return ids;
}

/** Commit one header/footer edit through the store, as the editor does. */
function edit(store: TreePackageStore, rId: string, ops: (part: OoxmlPart) => TreeDocOp[]) {
  const scope = { kind: 'headerFooter', rId } as const;
  const part = store.partFor(scope);
  if (!part) throw new Error(`no story for ${rId}`);
  const result = store.transact(scope, (ctx) => {
    for (const op of ops(part)) ctx.apply(op);
  });
  if (!result.ok) throw new Error(`edit refused: ${result.reason}`);
}

const splitFirstParagraph = (times: number) => (part: OoxmlPart) =>
  Array.from({ length: times }, () => ({
    op: 'splitParagraph' as const,
    paragraphId: paragraphIds(part)[0]!,
    offset: 0,
  }));

const joinFirstTwo = (part: OoxmlPart): TreeDocOp[] => {
  const [first, second] = paragraphIds(part);
  return [{ op: 'joinParagraphs', firstId: first!, secondId: second! }];
};

/** Lay out incrementally, then compare against a clean pass over the same tree. */
function expectIncrementalEqualsClean(store: TreePackageStore, incremental: () => SemanticLayout) {
  const live = incremental();
  const clean = pipeline(store)();
  expect(shapeOf(live)).toBe(shapeOf(clean));
  return live;
}

const headerHeight = (layout: SemanticLayout, partName: string) =>
  layout.pages.find((page) => page.header?.partName === partName)!.header!.box.height;

describe('a header edit that changes flow height: incremental equals clean', () => {
  // hf-variants, not the comprehensive fixture: there, the page that hosts the endnotes gets a
  // new `endnotes` record on every pass, so its page is never reused. That is a notes-lane
  // issue, not a furniture one.
  test('the session is live: an unchanged pass reuses the pages by identity', () => {
    const store = openStore('hf-variants.docx');
    const incremental = pipeline(store);
    const first = incremental();
    const second = incremental();
    expect(second.pages).toHaveLength(first.pages.length);
    second.pages.forEach((page, index) => expect(page).toBe(first.pages[index]!));
  });

  test('comprehensive: a taller header1 pushes the body down on its pages only', () => {
    const store = openStore('comprehensive-word-element-test.docx');
    const incremental = pipeline(store);
    const before = incremental();
    // header1 (rId6) is the default header of section 2, the longest section.
    edit(store, 'rId6', splitFirstParagraph(6));
    const after = expectIncrementalEqualsClean(store, incremental);
    expect(headerHeight(after, '/word/header1.xml')).toBeGreaterThan(
      headerHeight(before, '/word/header1.xml')
    );
    const top = (layout: SemanticLayout, partName: string) => {
      const page = layout.pages.find((candidate) => candidate.header?.partName === partName)!;
      return page.contentBox.y - page.box.y;
    };
    expect(top(after, '/word/header1.xml')).toBeGreaterThan(top(before, '/word/header1.xml'));
    // The other sections' headers and content boxes did not change.
    for (const partName of ['/word/header2.xml', '/word/header3.xml', '/word/header4.xml']) {
      expect(headerHeight(after, partName)).toBe(headerHeight(before, partName));
      expect(top(after, partName)).toBe(top(before, partName));
    }
  });

  test('comprehensive: growing then shrinking the header returns to the first layout', () => {
    const store = openStore('comprehensive-word-element-test.docx');
    const incremental = pipeline(store);
    const original = shapeOf(incremental());
    edit(store, 'rId6', splitFirstParagraph(3));
    expectIncrementalEqualsClean(store, incremental);
    for (let step = 0; step < 3; step += 1) {
      edit(store, 'rId6', joinFirstTwo);
      expectIncrementalEqualsClean(store, incremental);
    }
    expect(shapeOf(incremental())).toBe(original);
  });

  test('comprehensive: undo and redo of a header edit stay equal to a clean pass', () => {
    const store = openStore('comprehensive-word-element-test.docx');
    const incremental = pipeline(store);
    const original = shapeOf(incremental());
    edit(store, 'rId6', splitFirstParagraph(4));
    const grown = shapeOf(expectIncrementalEqualsClean(store, incremental));
    expect(store.undo()).not.toBeNull();
    expect(shapeOf(expectIncrementalEqualsClean(store, incremental))).toBe(original);
    expect(store.redo()).not.toBeNull();
    expect(shapeOf(expectIncrementalEqualsClean(store, incremental))).toBe(grown);
  });

  test('hf-variants: a header shared by two sections moves the body in both', () => {
    const store = openStore('hf-variants.docx');
    const incremental = pipeline(store);
    const before = incremental();
    // rId13 is section 2's default header; section 3 inherits it.
    edit(store, 'rId13', splitFirstParagraph(8));
    const after = expectIncrementalEqualsClean(store, incremental);
    const top = (layout: SemanticLayout, index: number) =>
      layout.pages[index]!.contentBox.y - layout.pages[index]!.box.y;
    // Pages 3 and 5 show the default header: section 2 and the inherited section 3.
    for (const index of [2, 4]) {
      expect(after.pages[index]!.header?.partName).toBe('/word/header3.xml');
      expect(top(after, index)).toBeGreaterThan(top(before, index));
    }
    // Pages that show another variant keep their content box.
    for (const index of [0, 1, 3]) expect(top(after, index)).toBe(top(before, index));
  });

  test('hf-tall-header: growing the default, then the first-page header', () => {
    const store = openStore('hf-tall-header.docx');
    const incremental = pipeline(store);
    incremental();
    // rId11 is the tall default header: split it to add lines. rId12 is the one-line first
    // header: type a line long enough to wrap, so the first page's push-down changes too.
    edit(store, 'rId11', splitFirstParagraph(2));
    expectIncrementalEqualsClean(store, incremental);
    edit(store, 'rId12', (part) => [
      {
        op: 'insertText',
        paragraphId: paragraphIds(part)[0]!,
        offset: 0,
        text: 'wrapping text '.repeat(20),
      },
    ]);
    const after = expectIncrementalEqualsClean(store, incremental);
    expect(after.pages[0]!.header?.partName).toBe('/word/header2.xml');
    expect(after.pages[0]!.header!.box.height).toBeGreaterThan(14 * 2);
  });
});
