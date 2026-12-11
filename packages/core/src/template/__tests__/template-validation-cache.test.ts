// The validation work of `report-designer-priorities` design D1: a body edit does not walk the
// header and footer parts again for their fonts, and the list prototype check reads nested
// lists in one walk with the same result as one walk for each list.

import { describe, expect, test } from 'bun:test';
import type { OoxmlPackage } from '../../store/package/ooxml-package.ts';
import type { OoxmlNode } from '../../store/package/ooxml-tree.ts';
import { TreePackageStore } from '../../store/store/tree-package-store.ts';
import { templateFonts, templateFontWalks } from '../template-fonts.ts';
import {
  collectTemplateMarkers,
  templateMarkerWalks,
  type TemplateControlMarker,
  type TemplateMarkerCollection,
} from '../template-markers.ts';
import { unsupportedPrototypeContent } from '../template-prototype-content.ts';
import { validateTemplate, validateTemplatePackage } from '../template-validate.ts';
import {
  cell,
  fieldParagraph,
  p,
  run,
  sdt,
  tbl,
  templateDocx,
  templateDocxBytes,
  tr,
} from './template-docx.ts';

const DOCUMENT = '/word/document.xml';

const fontRun = (font: string, text: string) =>
  `<w:r><w:rPr><w:rFonts w:ascii="${font}"/></w:rPr><w:t>${text}</w:t></w:r>`;

/** A template with a body, a header, and a footer, opened in a package store. */
function openStore(): TreePackageStore {
  const pkg = templateDocx({
    body: p(fontRun('Arial', 'Body')) + p(run('Second')),
    headers: [p(fontRun('Georgia', 'Header'))],
    footers: [p(fontRun('Verdana', 'Footer'))],
  });
  return new TreePackageStore(pkg, pkg.parts.get(DOCUMENT)!);
}

function firstParagraphId(pkg: OoxmlPackage): string {
  const find = (node: OoxmlNode): string | null => {
    if (node.kind === 'paragraph') return node.id;
    if (node.kind === 'textValue') return null;
    for (const child of node.children) {
      const found = find(child);
      if (found) return found;
    }
    return null;
  };
  return find(pkg.parts.get(DOCUMENT)!.root)!;
}

function typeInBody(store: TreePackageStore, text = 'x'): OoxmlPackage {
  const paragraphId = firstParagraphId(store.currentPackage());
  const result = store.transact({ kind: 'body' }, (ctx) => {
    ctx.apply({ op: 'insertText', paragraphId, offset: 0, text });
  });
  if (!result.ok) throw new Error(`edit refused: ${result.reason}`);
  return store.currentPackage();
}

describe('templateFonts: cache for each block and part object', () => {
  test('a body edit walks only the body root and the edited paragraph, not the header or footer', () => {
    const store = openStore();
    const before = store.currentPackage();
    const walks = templateFontWalks.nodes;
    expect(templateFonts(before)).toEqual(['Arial', 'Georgia', 'Verdana']);
    // Each part root and each paragraph: three roots and four paragraphs.
    expect(templateFontWalks.nodes - walks).toBe(7);

    const after = typeInBody(store);
    const again = templateFontWalks.nodes;
    expect(templateFonts(after)).toEqual(['Arial', 'Georgia', 'Verdana']);
    expect(templateFontWalks.nodes - again).toBe(2);

    // The same revision again walks nothing.
    const same = templateFontWalks.nodes;
    templateFonts(after);
    expect(templateFontWalks.nodes - same).toBe(0);
  });
});

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const BAD = new Set([
  'footnoteReference',
  'endnoteReference',
  'commentRangeStart',
  'commentRangeEnd',
  'commentReference',
]);

/** The walk of one prototype alone, as validation did before design D1: the test oracle. */
function firstUnsupported(nodes: readonly OoxmlNode[]): string | null {
  const walk = (node: OoxmlNode, depth: number): string | null => {
    if (node.kind === 'textValue' || depth > 256) return null;
    if (node.namespaceUri === W && BAD.has(node.localName)) return node.localName;
    for (const child of node.children) {
      const found = walk(child, depth + 1);
      if (found) return found;
    }
    return null;
  };
  for (const node of nodes) {
    const found = walk(node, 0);
    if (found) return found;
  }
  return null;
}

function expectSameAsOneWalkPerList(pkg: OoxmlPackage): void {
  const { markers } = collectTemplateMarkers(pkg);
  const found = unsupportedPrototypeContent(markers);
  const lists = markers.filter(
    (marker): marker is TemplateControlMarker => marker.form === 'control' && marker.kind === 'list'
  );
  expect(lists.length).toBeGreaterThan(0);
  for (const list of lists) {
    expect(found.get(list) ?? null).toBe(firstUnsupported(list.prototype!.nodes));
  }
}

describe('unsupported-prototype-content: one walk for nested lists', () => {
  const footnote = '<w:r><w:footnoteReference w:id="1"/></w:r>';
  const nested = sdt(
    'dx:list:a',
    p(run('A')) + sdt('dx:list:b', p(run('B')) + sdt('dx:list:c', p(run('C') + footnote)))
  );

  test('a footnote in the inner of three nested lists counts for each list', () => {
    const { problems } = validateTemplate(templateDocxBytes({ body: nested }));
    expect(problems.map((problem) => [problem.code, problem.path, problem.detail])).toEqual([
      ['unsupported-prototype-content', 'a', 'footnoteReference'],
      ['unsupported-prototype-content', 'b', 'footnoteReference'],
      ['unsupported-prototype-content', 'c', 'footnoteReference'],
    ]);
  });

  test('each list reports its own first element, as one walk for each list does', () => {
    const comment = '<w:commentRangeStart w:id="0"/>';
    const body =
      sdt(
        'dx:list:a',
        p(comment + run('A')) +
          sdt('dx:list:b', p(run('B')) + sdt('dx:list:c', p(run('C') + footnote)))
      ) +
      sdt('dx:list:d', p(run('clean'))) +
      nested;
    expectSameAsOneWalkPerList(templateDocx({ body }));
  });

  test('a list deeper than the depth bound of its outer list still reads its content', () => {
    // The package reader refuses this depth, so the tree is built by hand: 300 nested
    // elements put the inner list past the bound of the outer one.
    const element = (localName: string, children: OoxmlNode[]): OoxmlNode =>
      ({
        kind: 'generic',
        namespaceUri: W,
        localName,
        attributes: [],
        children,
      }) as unknown as OoxmlNode;
    const inner = element('p', [element('r', [element('footnoteReference', [])])]);
    let root = inner;
    for (let level = 0; level < 300; level += 1) root = element('tc', [root]);
    const list = (path: string, nodes: OoxmlNode[]) =>
      ({
        form: 'control',
        kind: 'list',
        path: { text: path },
        node: element('sdt', nodes),
        prototype: { form: 'content', itemCount: 1, nodes, rows: [] },
      }) as unknown as TemplateControlMarker;
    const outer = list('outer', [root]);
    const deep = list('inner', [inner]);
    const found = unsupportedPrototypeContent([outer, deep]);
    expect(found.get(outer)).toBeUndefined();
    expect(firstUnsupported([root])).toBeNull();
    expect(found.get(deep)).toBe('footnoteReference');
  });
});

/** The collection without node objects, so two walks of equal trees compare equal. */
function plain(collection: TemplateMarkerCollection): unknown {
  return JSON.parse(
    JSON.stringify(collection, (key, value: unknown) =>
      key === 'node' || key === 'paragraph' || key === 'prototype' ? undefined : value
    )
  );
}

describe('collectTemplateMarkers: cache for each unit of the body', () => {
  const body =
    p(run('Report')) +
    fieldParagraph('empresa') +
    sdt('dx:list:vendas', fieldParagraph('NOTA') + p(run('{{ TOTAL }}'))) +
    p(run('Issued for {{ cliente }}'));

  function openMarkerStore(): TreePackageStore {
    const pkg = templateDocx({
      body,
      headers: [fieldParagraph('titulo')],
      footers: [p(run('{{ rodape }}'))],
    });
    return new TreePackageStore(pkg, pkg.parts.get(DOCUMENT)!);
  }

  test('one edit walks one block, and the outline and validation share the walk', () => {
    const store = openMarkerStore();
    collectTemplateMarkers(store.currentPackage());

    const after = typeInBody(store);
    const walks = templateMarkerWalks.units;
    const outline = collectTemplateMarkers(after);
    const validation = validateTemplatePackage(after);
    // The edited body paragraph is the only unit walked again.
    expect(templateMarkerWalks.units - walks).toBe(1);
    expect(validation.markers).toBe(outline.markers);
  });

  test('the cached collection equals a walk of an uncached copy', () => {
    const store = openMarkerStore();
    collectTemplateMarkers(store.currentPackage());
    // A new keyword in the first block moves the index of every later marker.
    const after = typeInBody(store, '{{ numero }} ');
    const cached = collectTemplateMarkers(after);
    const fresh = collectTemplateMarkers(structuredClone(after));
    expect(cached.markers.map((marker) => marker.path.text)).toEqual([
      'numero',
      'empresa',
      'vendas',
      'NOTA',
      'TOTAL',
      'cliente',
      'titulo',
      'rodape',
    ]);
    expect(plain(cached)).toEqual(plain(fresh));
  });

  test('a lower marker cap stops in the same place as an uncached walk', () => {
    const store = openMarkerStore();
    const pkg = store.currentPackage();
    collectTemplateMarkers(pkg);
    for (const maxMarkers of [0, 1, 3, 4, 6]) {
      const cached = collectTemplateMarkers(pkg, { maxMarkers });
      const fresh = collectTemplateMarkers(structuredClone(pkg), { maxMarkers });
      expect(cached.truncated).toBe(true);
      expect(plain(cached)).toEqual(plain(fresh));
    }
  });
});

describe('collectTemplateMarkers: cache for each unit inside a table', () => {
  const field = (path: string) => sdt(`dx:field:${path}`, run(path), '<w:text/>');
  const merged = '<w:vMerge/>';
  // A header row, a row band with a nested band, and a band whose next row continues a
  // vertical merge from inside it, so the band check reports a problem.
  const table = tbl(
    tr(cell(run('Número')), cell(run('Total'))) +
      sdt(
        'dx:list:dias',
        tr(cell(field('DTACOMP')), cell(run('{{ $.company }}'))) +
          sdt('dx:list:vendas', tr(cell(field('NUMERO')), cell(field('TOTAL'))))
      ) +
      sdt(
        'dx:list:notas',
        tr(cell(field('TEXTO'), '<w:vMerge w:val="restart"/>'), cell(run('n')))
      ) +
      tr(cell(run(''), merged), cell(run('end')))
  );

  function paragraphWith(pkg: OoxmlPackage, text: string): string {
    const find = (node: OoxmlNode): string | null => {
      if (node.kind === 'textValue') return null;
      if (node.kind === 'paragraph') {
        const all = (n: OoxmlNode): string =>
          n.kind === 'textValue' ? n.value : n.children.map(all).join('');
        if (all(node) === text) return node.id;
      }
      for (const child of node.children) {
        const found = find(child);
        if (found) return found;
      }
      return null;
    };
    return find(pkg.parts.get(DOCUMENT)!.root)!;
  }

  function typeAt(store: TreePackageStore, text: string, insert: string): OoxmlPackage {
    const paragraphId = paragraphWith(store.currentPackage(), text);
    const result = store.transact({ kind: 'body' }, (ctx) => {
      ctx.apply({ op: 'insertText', paragraphId, offset: 0, text: insert });
    });
    if (!result.ok) throw new Error(`edit refused: ${result.reason}`);
    return store.currentPackage();
  }

  function openTableStore(): TreePackageStore {
    const pkg = templateDocx({ body: p(run('Intro')) + table + p(run('After')) });
    return new TreePackageStore(pkg, pkg.parts.get(DOCUMENT)!);
  }

  test('an edit in a header cell walks the table, the cell, and the paragraph again', () => {
    const store = openTableStore();
    const first = collectTemplateMarkers(store.currentPackage());
    expect(first.problems.map((problem) => problem.detail)).toEqual([
      'vertical-merge-crosses-band',
    ]);

    const after = typeAt(store, 'Número', 'x');
    const walks = templateMarkerWalks.units;
    const cached = collectTemplateMarkers(after);
    expect(templateMarkerWalks.units - walks).toBe(3);
    expect(plain(cached)).toEqual(plain(collectTemplateMarkers(structuredClone(after))));
  });

  test('a keyword typed in a nested band moves the later markers like an uncached walk', () => {
    const store = openTableStore();
    collectTemplateMarkers(store.currentPackage());
    const after = typeAt(store, 'NUMERO', '{{ CLIENTE }} ');
    const cached = collectTemplateMarkers(after);
    expect(cached.markers.map((marker) => marker.path.text)).toContain('CLIENTE');
    expect(plain(cached)).toEqual(plain(collectTemplateMarkers(structuredClone(after))));
    for (const maxMarkers of [2, 4, 5, 7]) {
      expect(plain(collectTemplateMarkers(after, { maxMarkers }))).toEqual(
        plain(collectTemplateMarkers(structuredClone(after), { maxMarkers }))
      );
    }
  });
});
