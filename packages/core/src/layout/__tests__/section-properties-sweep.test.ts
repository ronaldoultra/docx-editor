// `EG_SectPrContents` sweep (scoped-header-footer-editing task 11.6).
//
// Each member is in one of two states, and this file pins which:
//
// | Member            | Read by                         | Layout effect                        |
// | ----------------- | ------------------------------- | ------------------------------------ |
// | `w:pgBorders`     | `page-borders.ts`               | `PageRecord.pageBorders` frame       |
// | `w:vAlign`        | `section-properties.ts`         | body centred or bottom-aligned       |
// | `w:docGrid`       | `section-properties.ts`         | line pitch for `lines` grids         |
// | `w:bidi`          | `section-properties.ts`         | first column on the right            |
// | `w:rtlGutter`     | `section-properties.ts`         | gutter on the right margin           |
// | `w:formProt`      | `forms-protection.ts`           | none (editing lock only)             |
// | `w:lnNumType`     | nothing                         | deferred: no line numbers drawn      |
// | `w:textDirection` | nothing                         | deferred: horizontal text only       |
// | `w:noEndnote`     | nothing                         | deferred: endnotes are not suppressed |
//
// Every member round-trips through save/reopen whatever its layout state, because the canonical
// tree keeps `w:sectPr` children it does not model.

import { describe, expect, test } from 'bun:test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import {
  canonicalOoxmlFingerprint,
  type OoxmlNode,
  type OoxmlPart,
} from '../../store/package/ooxml-tree.ts';
import { readOoxmlPackage, writeOoxmlPackage } from '../../store/package/ooxml-package.ts';
import { sectionProtectsForms } from '../../store/store/forms-protection.ts';
import {
  createFixedMeasurer,
  enumerateDocumentSections,
  geometryOfSection,
  layoutSemanticDocument,
  type SemanticLayout,
} from '../index.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const measurer = createFixedMeasurer(6, 14);

/** Letter, 1in margins and a 0.5in gutter: 432pt of text width. */
const PAGE =
  '<w:pgSz w:w="12240" w:h="15840"/>' +
  '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="720"/>';

const paragraphs = (count: number) =>
  Array.from(
    { length: count },
    (_unused, index) => `<w:p><w:r><w:t>line ${index}</w:t></w:r></w:p>`
  ).join('');

function packageBytes(body: string): Uint8Array {
  return zipSync({
    '[Content_Types].xml': strToU8(
      `<Types xmlns="${CT}">` +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
        '</Types>'
    ),
    '_rels/.rels': strToU8(
      `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`
    ),
    'word/document.xml': strToU8(
      `<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${body}</w:body></w:document>`
    ),
  });
}

function mainOf(bytes: Uint8Array): OoxmlPart {
  const loaded = readOoxmlPackage(bytes);
  if (!loaded.ok) throw new Error(loaded.reason);
  return loaded.package.parts.get(loaded.package.mainDocumentPart)!;
}

/** One section: `count` paragraphs and a final `w:sectPr` with `extra` after the page setup. */
const section = (extra: string, count = 3) =>
  mainOf(packageBytes(`${paragraphs(count)}<w:sectPr>${PAGE}${extra}</w:sectPr>`));

const layout = (part: OoxmlPart): SemanticLayout => layoutSemanticDocument(part, 1, { measurer });
const firstPage = (extra: string, count = 3) => layout(section(extra, count)).pages[0]!;

/** Page, content box and fragment geometry: what a reader sees, nothing else. */
const shape = (part: OoxmlPart) =>
  JSON.stringify(
    layout(part).pages.map((page) => ({
      box: page.box,
      contentBox: page.contentBox,
      pageBorders: page.pageBorders ?? null,
      fragments: page.fragments.map((fragment) => fragment.box),
    }))
  );

describe('members with a layout effect', () => {
  test('w:pgBorders draws a page border frame', () => {
    expect(firstPage('').pageBorders).toBeUndefined();
    const page = firstPage(
      '<w:pgBorders w:offsetFrom="page">' +
        '<w:top w:val="single" w:sz="8" w:space="24" w:color="000000"/>' +
        '<w:bottom w:val="single" w:sz="8" w:space="24" w:color="000000"/>' +
        '</w:pgBorders>'
    );
    expect(page.pageBorders).toBeDefined();
  });

  test('w:vAlign="center" centres the body in the content box', () => {
    const top = firstPage('');
    expect(top.fragments[0]!.box.y).toBe(0);
    const page = firstPage('<w:vAlign w:val="center"/>');
    const first = page.fragments[0]!.box;
    const last = page.fragments.at(-1)!.box;
    const above = first.y;
    const below = page.contentBox.height - (last.y + last.height);
    expect(above).toBeGreaterThan(0);
    expect(above).toBeCloseTo(below, 6);
  });

  test('w:vAlign="bottom" ends the body at the bottom of the content box', () => {
    const page = firstPage('<w:vAlign w:val="bottom"/>');
    const last = page.fragments.at(-1)!.box;
    expect(last.y + last.height).toBeCloseTo(page.contentBox.height, 6);
  });

  test('w:docGrid type="lines" sets the line pitch', () => {
    const page = firstPage('<w:docGrid w:type="lines" w:linePitch="480"/>');
    const steps = page.fragments
      .slice(1)
      .map((fragment, index) => fragment.box.y - page.fragments[index]!.box.y);
    // 480 twips is 24pt per line.
    expect(steps).toEqual([24, 24]);
    // A grid with no type is no grid: the pitch is ignored.
    const plain = firstPage('<w:docGrid w:linePitch="480"/>');
    expect(plain.fragments[1]!.box.y - plain.fragments[0]!.box.y).not.toBe(24);
  });

  test('w:bidi puts the first column on the right', () => {
    const cols = '<w:cols w:num="2" w:space="720"/>';
    // 432pt and a 36pt gap: two 198pt columns.
    expect(firstPage(cols).fragments[0]!.box.x).toBe(0);
    expect(firstPage(cols + '<w:bidi/>').fragments[0]!.box.x).toBe(234);
  });

  test('w:rtlGutter moves the gutter from the left margin to the right one', () => {
    const left = geometryOfSection(enumerateDocumentSections(section(''))[0]!.properties);
    const right = geometryOfSection(
      enumerateDocumentSections(section('<w:rtlGutter/>'))[0]!.properties
    );
    // 1in margins plus a 0.5in gutter.
    expect([left.margin.left, left.margin.right]).toEqual([108, 72]);
    expect([right.margin.left, right.margin.right]).toEqual([72, 108]);
    const page = firstPage('<w:rtlGutter/>');
    expect(page.contentBox.x - page.box.x).toBe(72);
    expect(page.contentBox.width).toBe(432);
    // `w:val="0"` turns it off.
    expect(firstPage('<w:rtlGutter w:val="0"/>').contentBox.x - page.box.x).toBe(108);
  });

  test('w:formProt switches form protection per section, with no layout effect', () => {
    const body = (val: string) =>
      `<w:p><w:pPr><w:sectPr>${PAGE}<w:formProt w:val="${val}"/></w:sectPr></w:pPr><w:r><w:t>one</w:t></w:r></w:p>` +
      `<w:p><w:r><w:t>two</w:t></w:r></w:p><w:sectPr>${PAGE}</w:sectPr>`;
    const part = mainOf(packageBytes(body('0')));
    const [first, second] = paragraphIds(part);
    expect(sectionProtectsForms(part, first!)).toBe(false);
    // No `w:formProt` leaves the document's own protection in force.
    expect(sectionProtectsForms(part, second!)).toBe(true);
    expect(shape(part)).toBe(shape(mainOf(packageBytes(body('1')))));
  });
});

describe('members whose layout is deferred: read by nothing, painted as if absent', () => {
  test.each([
    ['w:lnNumType', '<w:lnNumType w:countBy="1" w:restart="newPage"/>'],
    ['w:textDirection', '<w:textDirection w:val="tbRl"/>'],
    ['w:noEndnote', '<w:noEndnote/>'],
  ])('%s lays out exactly like the same section without it', (_name, element) => {
    expect(shape(section(element))).toBe(shape(section('')));
  });
});

describe('every member round-trips', () => {
  // Schema order (`EG_SectPrContents`, ECMA-376 §17.6.17).
  const ALL =
    '<w:pgBorders w:offsetFrom="page"><w:top w:val="single" w:sz="8" w:space="24" w:color="000000"/></w:pgBorders>' +
    '<w:lnNumType w:countBy="5" w:start="1" w:distance="360" w:restart="newSection"/>' +
    '<w:pgNumType/>' +
    '<w:cols w:num="2" w:sep="1" w:equalWidth="0"><w:col w:w="2880" w:space="720"/><w:col w:w="5040"/></w:cols>' +
    '<w:formProt w:val="0"/>' +
    '<w:vAlign w:val="center"/>' +
    '<w:noEndnote/>' +
    '<w:textDirection w:val="lrTb"/>' +
    '<w:bidi/>' +
    '<w:rtlGutter/>' +
    '<w:docGrid w:type="lines" w:linePitch="360"/>';

  test('save/reopen keeps the section fingerprint and the element order', () => {
    const bytes = packageBytes(`${paragraphs(2)}<w:sectPr>${PAGE}${ALL}</w:sectPr>`);
    const loaded = readOoxmlPackage(bytes);
    if (!loaded.ok) throw new Error(loaded.reason);
    const saved = writeOoxmlPackage(loaded.package);
    const reopened = mainOf(saved);
    expect(canonicalOoxmlFingerprint(reopened)).toBe(canonicalOoxmlFingerprint(mainOf(bytes)));
    const xml = strFromU8(unzipSync(saved)['word/document.xml']!);
    const order = [
      ...xml.matchAll(
        /<w:(pgBorders|lnNumType|pgNumType|cols|formProt|vAlign|noEndnote|textDirection|bidi|rtlGutter|docGrid)\b/g
      ),
    ].map((match) => match[1]);
    expect(order).toEqual([
      'pgBorders',
      'lnNumType',
      'pgNumType',
      'cols',
      'formProt',
      'vAlign',
      'noEndnote',
      'textDirection',
      'bidi',
      'rtlGutter',
      'docGrid',
    ]);
    // Modeled parts re-emit normalized: the attributes are sorted, and every value survives.
    expect(xml).toContain(
      '<w:lnNumType w:countBy="5" w:distance="360" w:restart="newSection" w:start="1"/>'
    );
  });
});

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
