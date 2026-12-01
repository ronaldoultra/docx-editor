// Header/footer conformance over whole packages (scoped-header-footer-editing tasks 1.1–1.4).
//
// The store tests pin resolution on its own. These tests run the shipped chain end to end:
// package bytes → `resolveHeaderFooterResolutionBySection` → one laid-out story per resolved
// part → `layoutSemanticDocument` with `sectionFurniture` → the header and footer each page
// carries. Two fixtures are Word-authored packages; the variant and duplicate-reference
// packages are built here so each rule has one small document.

import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { strToU8, zipSync } from 'fflate';
import { readOoxmlPackage, type OoxmlPackage } from '../../store/package/ooxml-package.ts';
import {
  resolveHeaderFooterPartsBySection,
  resolveHeaderFooterResolutionBySection,
  type HeaderFooterVariant,
} from '../../store/package/hf-references.ts';
import {
  createFixedMeasurer,
  layoutHeaderFooterStory,
  layoutSemanticDocument,
  type PageFurniture,
} from '../index.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const WML = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const measurer = createFixedMeasurer(6, 14);

function load(bytes: Uint8Array): OoxmlPackage {
  const result = readOoxmlPackage(bytes);
  if (!result.ok) throw new Error(`package read failed: ${result.reason}`);
  return result.package;
}

const fixture = (name: string) =>
  load(new Uint8Array(readFileSync(new URL(`./fixtures/${name}`, import.meta.url))));

/** Lay each resolved part out once, as the document furniture source does. */
function sectionFurniture(pkg: OoxmlPackage): PageFurniture[] {
  const story = (part: Parameters<typeof layoutHeaderFooterStory>[0]) =>
    layoutHeaderFooterStory(part, 400, measurer, 'conformance');
  const stories = (parts: ReadonlyMap<HeaderFooterVariant, Parameters<typeof story>[0]>) =>
    new Map([...parts].map(([variant, part]) => [variant, story(part)] as const));
  return resolveHeaderFooterPartsBySection(pkg).map((section) => ({
    titlePage: section.titlePage,
    evenAndOddHeaders: section.evenAndOddHeaders,
    headers: stories(section.headers),
    footers: stories(section.footers),
  }));
}

interface PageFurnitureSummary {
  readonly header: string | null;
  readonly footer: string | null;
  readonly variant: string | null;
  readonly landscape: boolean;
}

function pages(pkg: OoxmlPackage): PageFurnitureSummary[] {
  const main = pkg.parts.get(pkg.mainDocumentPart);
  if (!main) throw new Error('no main document part');
  const layout = layoutSemanticDocument(main, 1, {
    measurer,
    sectionFurniture: sectionFurniture(pkg),
  });
  return layout.pages.map((page) => ({
    header: page.header?.partName ?? null,
    footer: page.footer?.partName ?? null,
    variant: page.header?.variant ?? null,
    landscape: page.box.width > page.box.height,
  }));
}

/** Collapse consecutive equal values: the order of the runs is what a section sequence shows. */
function runs<T>(values: readonly T[]): T[] {
  return values.filter((value, index) => index === 0 || value !== values[index - 1]);
}

interface BuiltPart {
  readonly name: string;
  readonly kind: 'header' | 'footer';
  readonly text: string;
  readonly rId: string;
}

/** A package with the given body and header/footer parts, plus optional settings. */
function build(body: string, parts: readonly BuiltPart[], settings = ''): Uint8Array {
  const overrides = parts
    .map(
      (part) => `<Override PartName="/word/${part.name}" ContentType="${WML}.${part.kind}+xml"/>`
    )
    .join('');
  const rels = parts
    .map(
      (part) => `<Relationship Id="${part.rId}" Type="${R}/${part.kind}" Target="${part.name}"/>`
    )
    .join('');
  const entries: Record<string, Uint8Array> = {
    '[Content_Types].xml': strToU8(
      `<Types xmlns="${CT}">` +
        `<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
        `<Override PartName="/word/document.xml" ContentType="${WML}.document.main+xml"/>` +
        (settings
          ? `<Override PartName="/word/settings.xml" ContentType="${WML}.settings+xml"/>`
          : '') +
        overrides +
        '</Types>'
    ),
    '_rels/.rels': strToU8(
      `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`
    ),
    'word/_rels/document.xml.rels': strToU8(
      `<Relationships xmlns="${REL}">${rels}` +
        (settings ? `<Relationship Id="rIdS" Type="${R}/settings" Target="settings.xml"/>` : '') +
        '</Relationships>'
    ),
    'word/document.xml': strToU8(
      `<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${body}</w:body></w:document>`
    ),
  };
  for (const part of parts) {
    const root = part.kind === 'header' ? 'hdr' : 'ftr';
    entries[`word/${part.name}`] = strToU8(
      `<w:${root} xmlns:w="${W}"><w:p><w:r><w:t>${part.text}</w:t></w:r></w:p></w:${root}>`
    );
  }
  if (settings)
    entries['word/settings.xml'] = strToU8(`<w:settings xmlns:w="${W}">${settings}</w:settings>`);
  return zipSync(entries);
}

const PAGE_SETUP =
  '<w:pgSz w:w="12240" w:h="15840"/>' +
  '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720"/>';
const sectPr = (content: string) => `<w:sectPr>${content}${PAGE_SETUP}</w:sectPr>`;
const p = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const pageBreak = '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
/** A paragraph that ends a section with the given `w:sectPr` content. */
const ending = (text: string, content: string) =>
  `<w:p><w:pPr>${sectPr(content)}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
const ref = (kind: 'header' | 'footer', type: HeaderFooterVariant, rId: string) =>
  `<w:${kind}Reference w:type="${type}" r:id="${rId}"/>`;

describe('1.1 per-section resolution and inheritance on Word-authored fixtures', () => {
  test('comprehensive fixture: each of the five sections resolves its own declared pair', () => {
    const resolution = resolveHeaderFooterResolutionBySection(
      fixture('comprehensive-word-element-test.docx')
    );
    expect(resolution).toHaveLength(5);
    const declared = resolution.map((section) => ({
      header: section.headers.get('default')?.rId ?? null,
      footer: section.footers.get('default')?.rId ?? null,
      inherited: section.headers.get('default')?.inherited ?? null,
    }));
    expect(declared).toEqual([
      { header: null, footer: null, inherited: null },
      { header: 'rId6', footer: 'rId7', inherited: false },
      { header: 'rId8', footer: 'rId9', inherited: false },
      { header: 'rId10', footer: 'rId11', inherited: false },
      { header: 'rId12', footer: 'rId13', inherited: false },
    ]);
    for (const section of resolution) {
      expect(section.titlePage).toBe(false);
      expect(section.evenAndOddHeaders).toBe(false);
    }
  });

  test('comprehensive fixture: pages paint the sections in order, landscape with its own pair', () => {
    const summary = pages(fixture('comprehensive-word-element-test.docx'));
    expect(runs(summary.map((page) => page.header))).toEqual([
      null,
      '/word/header1.xml',
      '/word/header2.xml',
      '/word/header3.xml',
      '/word/header4.xml',
    ]);
    expect(runs(summary.map((page) => page.footer))).toEqual([
      null,
      '/word/footer1.xml',
      '/word/footer2.xml',
      '/word/footer3.xml',
      '/word/footer4.xml',
    ]);
    // Header and footer change together at every section boundary.
    for (const page of summary) {
      expect(page.footer?.replace('footer', 'header') ?? null).toBe(page.header);
    }
    // The landscape section is the only one that paints header3.
    for (const page of summary) {
      expect(page.landscape).toBe(page.header === '/word/header3.xml');
    }
  });

  test('inheritance fixture: section 2 inherits both variants as inherited, not declared', () => {
    const resolution = resolveHeaderFooterResolutionBySection(
      fixture('section-inheritance-header-footer.docx')
    );
    expect(resolution).toHaveLength(2);
    const [first, second] = resolution;
    expect(first!.titlePage).toBe(true);
    expect(first!.headers.get('default')).toMatchObject({ rId: 'rId8', inherited: false });
    expect(first!.headers.get('first')).toMatchObject({ rId: 'rId10', inherited: false });
    expect(first!.footers.get('first')).toMatchObject({ rId: 'rId13', inherited: false });
    expect(second!.headers.get('default')).toMatchObject({
      rId: 'rId8',
      partName: '/word/header1.xml',
      inherited: true,
    });
    expect(second!.headers.get('first')).toMatchObject({ rId: 'rId10', inherited: true });
    expect(second!.footers.get('default')).toMatchObject({ rId: 'rId11', inherited: true });
    // `w:titlePg` is a section property, not a reference: it does not inherit.
    expect(second!.titlePage).toBe(false);
  });

  test('inheritance fixture: the inherited section paints its default pair', () => {
    const summary = pages(fixture('section-inheritance-header-footer.docx'));
    expect(summary.at(-1)).toMatchObject({
      header: '/word/header1.xml',
      footer: '/word/footer1.xml',
      variant: 'default',
    });
  });
});

describe('1.2 section-relative titlePg on a mid-document section', () => {
  // hf-variants: section 1 has a default pair only. Section 2 starts on document page 2 with
  // `w:titlePg` and spans two pages. Section 3 declares nothing, so it inherits section 2's
  // references but not its `w:titlePg`.
  const parts: BuiltPart[] = [
    { name: 'header1.xml', kind: 'header', text: 'S1', rId: 'rId11' },
    { name: 'header2.xml', kind: 'header', text: 'S2-FIRST', rId: 'rId12' },
    { name: 'header3.xml', kind: 'header', text: 'S2', rId: 'rId13' },
    { name: 'footer1.xml', kind: 'footer', text: 'S2-FIRST-FOOT', rId: 'rId14' },
  ];
  const nextPage = '<w:type w:val="nextPage"/>';
  const body = (settings: string) =>
    build(
      ending('one', ref('header', 'default', 'rId11')) +
        p('two') +
        pageBreak +
        ending(
          'two more',
          ref('header', 'default', 'rId13') +
            ref('header', 'first', 'rId12') +
            ref('footer', 'first', 'rId14') +
            nextPage +
            '<w:titlePg/>'
        ) +
        p('three') +
        sectPr(nextPage),
      parts,
      settings
    );

  test('the first page of section 2 is document page 2 and paints the first variant', () => {
    expect(pages(load(body(''))).map((page) => [page.header, page.variant])).toEqual([
      ['/word/header1.xml', 'default'],
      ['/word/header2.xml', 'first'],
      ['/word/header3.xml', 'default'],
      ['/word/header3.xml', 'default'],
    ]);
  });

  test('the first variant is blank where only a footer declares it', () => {
    // Section 2 declares a first footer, so its first page shows that footer. Pages that use
    // the default variant have no default footer in any section, so they paint none.
    expect(pages(load(body(''))).map((page) => page.footer)).toEqual([
      null,
      '/word/footer1.xml',
      null,
      null,
    ]);
  });

  test('titlePg wins over even/odd on an even document page', () => {
    const summary = pages(load(body('<w:evenAndOddHeaders/>')));
    // Document page 2 is even, but it is also section 2's first page.
    expect(summary[1]).toMatchObject({ header: '/word/header2.xml', variant: 'first' });
    // Page 3 is odd and inside section 2: the default header. Page 4 is even with no even
    // header declared anywhere, so it paints blank rather than falling back to default.
    expect(summary[2]).toMatchObject({ header: '/word/header3.xml', variant: 'default' });
    expect(summary[3]!.header).toBeNull();
  });
});

describe('1.3 the first section with no reference is blank', () => {
  test('comprehensive fixture: section 1 paints no header or footer from a later section', () => {
    const resolution = resolveHeaderFooterResolutionBySection(
      fixture('comprehensive-word-element-test.docx')
    );
    expect(resolution[0]!.headers.size).toBe(0);
    expect(resolution[0]!.footers.size).toBe(0);
    const summary = pages(fixture('comprehensive-word-element-test.docx'));
    const firstPaintedIndex = summary.findIndex((page) => page.header !== null);
    expect(firstPaintedIndex).toBeGreaterThan(0);
    for (const page of summary.slice(0, firstPaintedIndex)) {
      expect(page).toMatchObject({ header: null, footer: null });
    }
  });
});

describe('1.4 reference fail-open and duplicate references', () => {
  const parts: BuiltPart[] = [
    { name: 'header1.xml', kind: 'header', text: 'FIRST-DECLARED', rId: 'rId7' },
    { name: 'header2.xml', kind: 'header', text: 'SECOND-DECLARED', rId: 'rId8' },
  ];

  test('the first of two resolvable references of one type wins', () => {
    // Engine rule, not yet confirmed in Word (task 3.6).
    const pkg = load(
      build(
        p('body') + sectPr(ref('header', 'default', 'rId7') + ref('header', 'default', 'rId8')),
        parts
      )
    );
    expect(resolveHeaderFooterResolutionBySection(pkg)[0]!.headers.get('default')).toMatchObject({
      rId: 'rId7',
      partName: '/word/header1.xml',
    });
    expect(pages(pkg)[0]!.header).toBe('/word/header1.xml');
  });

  test('a dangling reference paints blank and does not refuse the document', () => {
    const pkg = load(build(p('body') + sectPr(ref('header', 'default', 'rId99')), parts));
    expect(resolveHeaderFooterResolutionBySection(pkg)[0]!.headers.size).toBe(0);
    const summary = pages(pkg);
    expect(summary).toHaveLength(1);
    expect(summary[0]!.header).toBeNull();
  });

  // A reference that resolves to nothing counts as not declared, so the slot inherits.
  test('a dangling later section keeps the inherited part instead of clearing it', () => {
    const pkg = load(
      build(
        ending('one', ref('header', 'default', 'rId7')) +
          p('two') +
          sectPr('<w:type w:val="nextPage"/>' + ref('header', 'default', 'rId99')),
        parts
      )
    );
    const second = resolveHeaderFooterResolutionBySection(pkg)[1]!;
    expect(second.headers.get('default')).toMatchObject({ rId: 'rId7', inherited: true });
  });
});
