// Header/footer fixture conformance (scoped-header-footer-editing §8).
//
// `scripts/create-hf-fixtures.mjs` authors the `hf-*.docx` fixtures; each one exercises one
// rule. The comprehensive fixture is Word-authored and serves as the round-trip and tolerance
// fixture. Every expectation states the Word behaviour it stands for.

import { describe, expect, test } from 'bun:test';
import { strFromU8, unzipSync } from 'fflate';
import { canonicalOoxmlFingerprint } from '../../store/package/ooxml-tree.ts';
import { diffSemanticDigests, semanticDigest } from '../../store/package/ooxml-digest.ts';
import { writeOoxmlPackage } from '../../store/package/ooxml-package.ts';
import { resolveHeaderFooterResolutionBySection } from '../../store/package/hf-references.ts';
import {
  fixture,
  layoutPages,
  loadPackage,
  type Page,
  storyText,
} from './support/furniture-pages.ts';

/** Content-box insets relative to the sheet: pages stack in one coordinate space. */
const insets = (page: Page) => ({
  top: page.contentBox.y - page.box.y,
  bottom: page.box.y + page.box.height - (page.contentBox.y + page.contentBox.height),
});

const furniture = (page: Page) => ({
  header: storyText(page.header),
  headerVariant: page.header?.variant ?? null,
  footer: storyText(page.footer),
});

describe('8.1 hf-variants.docx: mid-document titlePg with even/odd headers', () => {
  const pages = layoutPages(fixture('hf-variants.docx'));

  test('five pages, three sections', () => {
    expect(pages).toHaveLength(5);
    expect(resolveHeaderFooterResolutionBySection(fixture('hf-variants.docx'))).toHaveLength(3);
  });

  test('each page shows the variant Word picks', () => {
    expect(pages.map(furniture)).toEqual([
      // Section 1, document page 1: odd, no titlePg.
      { header: 'S1-DEFAULT', headerVariant: 'default', footer: 'ALL-DEFAULT-FOOTER' },
      // Section 2's first page is document page 2. titlePg wins over even. No section
      // declares a first footer, so the footer is blank rather than the default one.
      { header: 'S2-FIRST', headerVariant: 'first', footer: null },
      // Document page 3: odd.
      { header: 'S2-DEFAULT', headerVariant: 'default', footer: 'ALL-DEFAULT-FOOTER' },
      // Section 3 inherits the even header but not titlePg: document page 4 is even.
      { header: 'S2-EVEN', headerVariant: 'even', footer: null },
      { header: 'S2-DEFAULT', headerVariant: 'default', footer: 'ALL-DEFAULT-FOOTER' },
    ]);
  });

  test('section 3 reports every inherited slot as inherited and titlePg as off', () => {
    const third = resolveHeaderFooterResolutionBySection(fixture('hf-variants.docx'))[2]!;
    expect(third.titlePage).toBe(false);
    expect(third.evenAndOddHeaders).toBe(true);
    for (const variant of ['default', 'first', 'even'] as const) {
      expect(third.headers.get(variant)?.inherited).toBe(true);
    }
    expect(third.footers.get('default')?.inherited).toBe(true);
  });
});

describe('8.2 hf-first-section-blank.docx: the first section declares no reference', () => {
  test('section 1 paints blank, section 3 inherits section 2', () => {
    const pkg = fixture('hf-first-section-blank.docx');
    expect(layoutPages(pkg).map(furniture)).toEqual([
      { header: null, headerVariant: null, footer: null },
      { header: 'DEFAULT-HEADER', headerVariant: 'default', footer: 'DEFAULT-FOOTER' },
      { header: 'DEFAULT-HEADER', headerVariant: 'default', footer: 'DEFAULT-FOOTER' },
    ]);
    const [first, second, third] = resolveHeaderFooterResolutionBySection(pkg);
    expect(first!.headers.size + first!.footers.size).toBe(0);
    expect(second!.headers.get('default')?.inherited).toBe(false);
    expect(third!.headers.get('default')?.inherited).toBe(true);
    expect(third!.footers.get('default')?.inherited).toBe(true);
  });
});

describe('8.3 hf-tall-header.docx: furniture taller than its margin', () => {
  const pages = layoutPages(fixture('hf-tall-header.docx'));
  // `w:pgMar`: top and bottom 1440 twips (72pt), header and footer distance 720 twips (36pt).
  const MARGIN = 72;
  const DISTANCE = 36;

  test('a short first-page header keeps the authored margin', () => {
    expect(pages[0]!.header?.variant).toBe('first');
    expect(pages[0]!.header!.box.height + DISTANCE).toBeLessThan(MARGIN);
    expect(insets(pages[0]!).top).toBe(MARGIN);
  });

  test('a tall header pushes the body down, and a tall footer pushes it up', () => {
    const page = pages[1]!;
    const header = page.header!;
    const footer = page.footer!;
    expect(header.variant).toBe('default');
    expect(DISTANCE + header.box.height).toBeGreaterThan(MARGIN);
    expect(insets(page).top).toBeCloseTo(DISTANCE + header.box.height, 6);
    // The body starts where the header box ends.
    expect(page.contentBox.y).toBeCloseTo(header.box.y + header.box.height, 6);
    expect(DISTANCE + footer.box.height).toBeGreaterThan(MARGIN);
    expect(insets(page).bottom).toBeCloseTo(DISTANCE + footer.box.height, 6);
    expect(page.contentBox.y + page.contentBox.height).toBeCloseTo(footer.box.y, 6);
  });

  test('a negative top margin is exact: the tall header overlaps the body', () => {
    const page = pages[2]!;
    expect(storyText(page.header)).toContain('Tall header line 8');
    expect(insets(page).top).toBe(MARGIN);
    expect(page.header!.box.y + page.header!.box.height).toBeGreaterThan(page.contentBox.y);
    // The bottom margin is positive, so the inherited tall footer still pushes.
    expect(insets(page).bottom).toBeCloseTo(DISTANCE + page.footer!.box.height, 6);
  });
});

describe('8.4 hf-page-numbering.docx: w:pgNumType and SECTIONPAGES', () => {
  test('stale cached results are replaced by projected page numbers', () => {
    expect(
      layoutPages(fixture('hf-page-numbering.docx')).map((page) => storyText(page.footer))
    ).toEqual([
      // Empty `<w:pgNumType/>`: physical numbering.
      'Page 1',
      'Page 2',
      // `w:start="1" w:fmt="lowerRoman"`, and SECTIONPAGES counts this section only.
      'Page i of 3',
      'Page ii of 3',
      'Page iii of 3',
      // No `w:start`: numbering continues from section 2 in the default decimal format.
      // NUMPAGES counts every page of the document.
      '4 / 6',
    ]);
  });
});

describe('8.5 hf-real-tabs.docx: w:tab against each section own stops', () => {
  const pages = layoutPages(fixture('hf-real-tabs.docx'));
  // Text widths in points: Letter portrait, Letter landscape, A4 with 2cm margins.
  const widths = [468, 648, 481.9];

  /** The left and right edge of each tab-separated segment of the header's one line. */
  function segments(page: Page) {
    const fragment = page.header!.fragments[0]!;
    if (fragment.kind !== 'paragraph') throw new Error('expected a paragraph');
    const result: { left: number; right: number }[] = [];
    let current: { left: number; right: number } | null = null;
    for (const span of fragment.lines![0]!.spans) {
      if (span.text === '\t') {
        current = null;
        continue;
      }
      if (!current) result.push((current = { left: span.box.x, right: span.box.x }));
      current.right = span.box.x + span.box.width;
    }
    return result;
  }

  test('each section has its own header part', () => {
    expect(pages.map((page) => page.header?.partName)).toEqual([
      '/word/header1.xml',
      '/word/header2.xml',
      '/word/header3.xml',
    ]);
  });

  test('two w:tab elements reach the center and right stops of that section', () => {
    pages.forEach((page, index) => {
      const width = widths[index]!;
      const label = ['P', 'L', 'A'][index]!;
      expect(storyText(page.header)).toBe(`${label}-L\t${label}-C\t${label}-R`);
      const [left, centre, right] = segments(page);
      expect(left!.left).toBe(0);
      // A center stop centres the text after it; a right stop ends the text after it.
      expect((centre!.left + centre!.right) / 2).toBeCloseTo(width / 2, 6);
      expect(right!.right).toBeCloseTo(width, 6);
    });
  });
});

describe('8.6 comprehensive-word-element-test.docx: round-trip and tolerance', () => {
  const NAMES = [
    'comprehensive-word-element-test.docx',
    'section-inheritance-header-footer.docx',
    'hf-variants.docx',
    'hf-first-section-blank.docx',
    'hf-tall-header.docx',
    'hf-page-numbering.docx',
    'hf-real-tabs.docx',
  ];

  test.each(NAMES)('%s: save/reopen keeps every part fingerprint and digest', (name) => {
    const pkg = fixture(name);
    const reopened = loadPackage(writeOoxmlPackage(pkg));
    expect([...reopened.parts.keys()].sort()).toEqual([...pkg.parts.keys()].sort());
    for (const [partName, before] of pkg.parts) {
      expect(canonicalOoxmlFingerprint(reopened.parts.get(partName)!)).toBe(
        canonicalOoxmlFingerprint(before)
      );
    }
    const parts = (source: typeof pkg) => [...source.parts.values()];
    expect(
      diffSemanticDigests(semanticDigest(parts(pkg)), semanticDigest(parts(reopened)))
    ).toEqual([]);
    expect(resolveHeaderFooterResolutionBySection(reopened).map(slotNames)).toEqual(
      resolveHeaderFooterResolutionBySection(pkg).map(slotNames)
    );
  });

  test('comprehensive: the empty w:pgNumType and w:cols/@w:sep survive the save', () => {
    const saved = unzipSync(writeOoxmlPackage(fixture('comprehensive-word-element-test.docx')));
    const xml = strFromU8(saved['word/document.xml']!);
    // An empty element stays empty: not dropped, not filled with defaults.
    expect(xml.match(/<w:pgNumType\/>/g)).toHaveLength(5);
    expect(xml).not.toMatch(/<w:pgNumType [^/]/);
    expect(xml).toMatch(/<w:cols [^>]*w:sep="(true|1|on)"/);
  });

  test('comprehensive: every footer projects PAGE and NUMPAGES from physical numbering', () => {
    const pages = layoutPages(fixture('comprehensive-word-element-test.docx'));
    const total = pages.length;
    expect(storyText(pages[0]!.footer)).toBeNull();
    for (const page of pages.slice(1)) {
      const text = storyText(page.footer)!;
      const number = page.index + 1;
      // footer2 and footer3 have PAGE only; footer1 and footer4 have PAGE and NUMPAGES.
      expect(text).toMatch(new RegExp(`Page ${number}( of ${total})?\\b`));
    }
  });
});

function slotNames(section: ReturnType<typeof resolveHeaderFooterResolutionBySection>[number]) {
  const names = (slots: typeof section.headers) =>
    [...slots].map(([variant, slot]) => `${variant}:${slot.partName}:${slot.inherited}`).sort();
  return {
    headers: names(section.headers),
    footers: names(section.footers),
    titlePage: section.titlePage,
  };
}
