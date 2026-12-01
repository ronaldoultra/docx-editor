// Build the header and footer conformance fixtures for `scoped-header-footer-editing` §8.
//
// Each fixture is a small, hand-authored WordprocessingML package that exercises one rule.
// The output is deterministic (fixed zip dates), so a rerun changes no bytes unless this
// script changes. Run it from the repository root:
//
//   node scripts/create-hf-fixtures.mjs
//
// The fixtures land in `packages/core/src/layout/__tests__/fixtures/`, next to the
// Word-authored ones the conformance tests also read.

import { strToU8, zipSync } from 'fflate';
import { writeFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

const OUT = new URL('../packages/core/src/layout/__tests__/fixtures/', import.meta.url);

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const WML = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const ZIP_DATE = new Date('2026-01-01T00:00:00Z');

// ---------------------------------------------------------------------------------------------
// WordprocessingML snippets

const run = (text) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const paragraph = (inner, pPr = '') => `<w:p>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${inner}</w:p>`;
const p = (text) => paragraph(run(text));
const pageBreak = paragraph('<w:r><w:br w:type="page"/></w:r>');
/** A complex field with a stale cached result, as Word writes it. */
const complexField = (instruction, cached) =>
  '<w:r><w:fldChar w:fldCharType="begin"/></w:r>' +
  `<w:r><w:instrText xml:space="preserve"> ${instruction} </w:instrText></w:r>` +
  '<w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
  run(cached) +
  '<w:r><w:fldChar w:fldCharType="end"/></w:r>';
const simpleField = (instruction, cached) =>
  `<w:fldSimple w:instr=" ${instruction} ">${run(cached)}</w:fldSimple>`;
const ref = (kind, type, rId) => `<w:${kind}Reference w:type="${type}" r:id="${rId}"/>`;

/** `w:sectPr` content in schema order: references first, then the page setup. */
function sectPr({
  refs = '',
  type = '',
  width = 12240,
  height = 15840,
  landscape = false,
  margins = {},
  pgNumType = '<w:pgNumType/>',
  titlePg = false,
} = {}) {
  const m = {
    top: 1440,
    right: 1440,
    bottom: 1440,
    left: 1440,
    header: 720,
    footer: 720,
    ...margins,
  };
  return (
    '<w:sectPr>' +
    refs +
    (type ? `<w:type w:val="${type}"/>` : '') +
    `<w:pgSz w:w="${width}" w:h="${height}"${landscape ? ' w:orient="landscape"' : ''}/>` +
    `<w:pgMar w:top="${m.top}" w:right="${m.right}" w:bottom="${m.bottom}" w:left="${m.left}" ` +
    `w:header="${m.header}" w:footer="${m.footer}" w:gutter="0"/>` +
    pgNumType +
    (titlePg ? '<w:titlePg/>' : '') +
    '</w:sectPr>'
  );
}

/** The last paragraph of a section that is not the final one. */
const ending = (text, properties) => paragraph(run(text), sectPr(properties));

// ---------------------------------------------------------------------------------------------
// Package assembly

/**
 * @param {object} spec
 * @param {string} spec.body `w:body` content, final `w:sectPr` included.
 * @param {Array<{ name: string, kind: 'header' | 'footer', rId: string, body: string }>} spec.parts
 * @param {string} [spec.settings] `w:settings` content.
 */
function docx({ body, parts, settings }) {
  const overrides = [
    `<Override PartName="/word/document.xml" ContentType="${WML}.document.main+xml"/>`,
    `<Override PartName="/word/styles.xml" ContentType="${WML}.styles+xml"/>`,
    `<Override PartName="/word/settings.xml" ContentType="${WML}.settings+xml"/>`,
    ...parts.map(
      (part) => `<Override PartName="/word/${part.name}" ContentType="${WML}.${part.kind}+xml"/>`
    ),
  ];
  const rels = [
    `<Relationship Id="rId1" Type="${R}/styles" Target="styles.xml"/>`,
    `<Relationship Id="rId2" Type="${R}/settings" Target="settings.xml"/>`,
    ...parts.map(
      (part) => `<Relationship Id="${part.rId}" Type="${R}/${part.kind}" Target="${part.name}"/>`
    ),
  ];
  const files = {
    '[Content_Types].xml':
      `<Types xmlns="${CT}">` +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      overrides.join('') +
      '</Types>',
    '_rels/.rels':
      `<Relationships xmlns="${REL}">` +
      `<Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/>` +
      '</Relationships>',
    'word/_rels/document.xml.rels': `<Relationships xmlns="${REL}">${rels.join('')}</Relationships>`,
    'word/styles.xml': `<w:styles xmlns:w="${W}"/>`,
    'word/settings.xml': `<w:settings xmlns:w="${W}">${settings ?? ''}</w:settings>`,
    'word/document.xml': `<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${body}</w:body></w:document>`,
  };
  for (const part of parts) {
    const root = part.kind === 'header' ? 'hdr' : 'ftr';
    files[`word/${part.name}`] =
      `<w:${root} xmlns:w="${W}" xmlns:r="${R}">${part.body}</w:${root}>`;
  }
  const entries = {};
  for (const [name, xml] of Object.entries(files)) {
    entries[name] = [strToU8(XML_DECL + xml), { mtime: ZIP_DATE }];
  }
  return zipSync(entries, { level: 9 });
}

const hf = (name, kind, rId, body) => ({ name, kind, rId, body });

// ---------------------------------------------------------------------------------------------
// §8.1 hf-variants.docx — mid-document `w:titlePg` on a `nextPage` section, with even/odd.
//
// Section 1 (page 1): default header and footer.
// Section 2 (pages 2–3): `w:titlePg`, first + default + even headers. Its first page is
//   document page 2, which is even, so `first` must win over `even`.
// Section 3 (pages 4–5): declares nothing. It inherits every header and the footer, but not
//   `w:titlePg`. `w:evenAndOddHeaders` is on, and no section declares a first or even footer,
//   so those pages paint no footer.

const variants = docx({
  settings: '<w:evenAndOddHeaders/>',
  parts: [
    hf('header1.xml', 'header', 'rId11', p('S1-DEFAULT')),
    hf('header2.xml', 'header', 'rId12', p('S2-FIRST')),
    hf('header3.xml', 'header', 'rId13', p('S2-DEFAULT')),
    hf('header4.xml', 'header', 'rId14', p('S2-EVEN')),
    hf('footer1.xml', 'footer', 'rId15', p('ALL-DEFAULT-FOOTER')),
  ],
  body:
    ending('Section 1, page 1', {
      refs: ref('header', 'default', 'rId11') + ref('footer', 'default', 'rId15'),
    }) +
    p('Section 2, page 2') +
    pageBreak +
    ending('Section 2, page 3', {
      refs:
        ref('header', 'default', 'rId13') +
        ref('header', 'first', 'rId12') +
        ref('header', 'even', 'rId14'),
      type: 'nextPage',
      titlePg: true,
    }) +
    p('Section 3, page 4') +
    pageBreak +
    p('Section 3, page 5') +
    sectPr({ type: 'nextPage' }),
});

// ---------------------------------------------------------------------------------------------
// §8.2 hf-first-section-blank.docx — the first section declares no reference.
//
// Derived from `section-inheritance-header-footer.docx`, with a leading section that has no
// header or footer. Section 1 must paint blank, never a later section's part. Section 3
// declares nothing and inherits section 2's pair.

const firstSectionBlank = docx({
  parts: [
    hf('header1.xml', 'header', 'rId11', p('DEFAULT-HEADER')),
    hf('footer1.xml', 'footer', 'rId12', p('DEFAULT-FOOTER')),
  ],
  body:
    ending('Section 1 has no header or footer', {}) +
    ending('Section 2 declares the pair', {
      refs: ref('header', 'default', 'rId11') + ref('footer', 'default', 'rId12'),
      type: 'nextPage',
    }) +
    p('Section 3 inherits the pair') +
    sectPr({ type: 'nextPage' }),
});

// ---------------------------------------------------------------------------------------------
// §8.3 hf-tall-header.docx — header and footer taller than their margins.
//
// Section 1 (pages 1–2): `w:titlePg` with a one-line first header, an eight-line default
//   header, and a six-line default footer. Page 1 keeps the authored margin; page 2 pushes
//   the body below the header and above the footer.
// Section 2 (page 3): a negative top margin, which is exact (ECMA-376 §17.6.11). It inherits
//   the tall header, which overlaps the body instead of pushing it.

const lines = (label, count) =>
  Array.from({ length: count }, (_unused, index) => p(`${label} line ${index + 1}`)).join('');

const tallHeader = docx({
  parts: [
    hf('header1.xml', 'header', 'rId11', lines('Tall header', 8)),
    hf('header2.xml', 'header', 'rId12', p('Short first header')),
    hf('footer1.xml', 'footer', 'rId13', lines('Tall footer', 6)),
  ],
  body:
    p('Section 1, page 1') +
    pageBreak +
    ending('Section 1, page 2', {
      refs:
        ref('header', 'default', 'rId11') +
        ref('header', 'first', 'rId12') +
        ref('footer', 'default', 'rId13'),
      titlePg: true,
    }) +
    p('Section 2, exact top margin') +
    sectPr({ type: 'nextPage', margins: { top: -1440 } }),
});

// ---------------------------------------------------------------------------------------------
// §8.4 hf-page-numbering.docx — `w:pgNumType` and SECTIONPAGES.
//
// Section 1 (pages 1–2): empty `<w:pgNumType/>`, footer `Page {PAGE}`.
// Section 2 (pages 3–5): `w:start="1" w:fmt="lowerRoman"`, footer
//   `Page {PAGE} of {SECTIONPAGES}`, with SECTIONPAGES as a simple field.
// Section 3 (page 6): no `w:start`, so numbering continues from section 2; footer
//   `{PAGE} / {NUMPAGES}`.
// Every cached result is stale on purpose: layout must project, not paint the cache.

const pageNumbering = docx({
  parts: [
    hf('footer1.xml', 'footer', 'rId11', paragraph(run('Page ') + complexField('PAGE', '9'))),
    hf(
      'footer2.xml',
      'footer',
      'rId12',
      paragraph(
        run('Page ') +
          complexField('PAGE \\* MERGEFORMAT', '9') +
          run(' of ') +
          simpleField('SECTIONPAGES', '9')
      )
    ),
    hf(
      'footer3.xml',
      'footer',
      'rId13',
      paragraph(complexField('PAGE', '9') + run(' / ') + complexField('NUMPAGES', '9'))
    ),
  ],
  body:
    p('Section 1, page 1') +
    pageBreak +
    ending('Section 1, page 2', { refs: ref('footer', 'default', 'rId11') }) +
    p('Section 2, page i') +
    pageBreak +
    p('Section 2, page ii') +
    pageBreak +
    ending('Section 2, page iii', {
      refs: ref('footer', 'default', 'rId12'),
      type: 'nextPage',
      pgNumType: '<w:pgNumType w:fmt="lowerRoman" w:start="1"/>',
    }) +
    p('Section 3, page 4') +
    sectPr({ refs: ref('footer', 'default', 'rId13'), type: 'nextPage' }),
});

// ---------------------------------------------------------------------------------------------
// §8.5 hf-real-tabs.docx — `w:tab` elements against each section's own tab stops.
//
// Three sections of different widths. Each header is `LEFT<tab/>CENTER<tab/>RIGHT` with a
// center stop at the middle of that section's text width and a right stop at its end.

function tabHeader(label, textWidthTwips) {
  const tabs =
    '<w:tabs>' +
    `<w:tab w:val="center" w:pos="${textWidthTwips / 2}"/>` +
    `<w:tab w:val="right" w:pos="${textWidthTwips}"/>` +
    '</w:tabs>';
  return paragraph(
    run(`${label}-L`) +
      '<w:r><w:tab/></w:r>' +
      run(`${label}-C`) +
      '<w:r><w:tab/></w:r>' +
      run(`${label}-R`),
    tabs
  );
}

const realTabs = docx({
  parts: [
    // Letter portrait, 1in margins: 9360 twips of text.
    hf('header1.xml', 'header', 'rId11', tabHeader('P', 9360)),
    // Letter landscape, 1in margins: 12960 twips.
    hf('header2.xml', 'header', 'rId12', tabHeader('L', 12960)),
    // A4 portrait, 2cm margins: 11906 - 2 * 1134 = 9638 twips.
    hf('header3.xml', 'header', 'rId13', tabHeader('A', 9638)),
  ],
  body:
    ending('Letter portrait', { refs: ref('header', 'default', 'rId11') }) +
    ending('Letter landscape', {
      refs: ref('header', 'default', 'rId12'),
      type: 'nextPage',
      width: 15840,
      height: 12240,
      landscape: true,
    }) +
    p('A4 portrait') +
    sectPr({
      refs: ref('header', 'default', 'rId13'),
      type: 'nextPage',
      width: 11906,
      height: 16838,
      margins: { top: 1134, right: 1134, bottom: 1134, left: 1134 },
    }),
});

// ---------------------------------------------------------------------------------------------

const fixtures = {
  'hf-variants.docx': variants,
  'hf-first-section-blank.docx': firstSectionBlank,
  'hf-tall-header.docx': tallHeader,
  'hf-page-numbering.docx': pageNumbering,
  'hf-real-tabs.docx': realTabs,
};

for (const [name, bytes] of Object.entries(fixtures)) {
  const target = new URL(name, OUT);
  writeFileSync(target, bytes);
  console.log(`wrote ${fileURLToPath(target)} (${bytes.length} bytes)`);
}
