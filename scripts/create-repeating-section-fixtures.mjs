// Build the repeating section fixture for `template-report-generation` task 1.1.
//
// The package copies the markup that Word writes for its Repeating Section Content Control:
// a `w15:repeatingSection` control whose content holds one `w15:repeatingSectionItem`
// control for each item. The output is deterministic (fixed zip dates and fixed ids), so a
// rerun changes no bytes unless this script changes. Run it from the repository root:
//
//   node scripts/create-repeating-section-fixtures.mjs
//
// The fixture lands in `packages/core/src/store/__tests__/fixtures/`.
//
// Content:
// - A block-level section `items` (control id 1001) with one item (id 1002). The item holds
//   two paragraphs. The first paragraph holds a nested plain text control `itemName`
//   (id 1003) and a bookmark `ItemNote` (bookmark id 0).
// - A table with a column header row (`w:tblHeader`) and a row-level section `rows`
//   (id 1004) with one item (id 1005). The item wraps three rows.
// - Every paragraph carries a `w14:paraId` and a `w14:textId`, as Word writes them.

import { strToU8, zipSync } from 'fflate';
import { mkdirSync, writeFileSync } from 'node:fs';
import { fileURLToPath } from 'node:url';

const OUT = new URL('../packages/core/src/store/__tests__/fixtures/', import.meta.url);

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const MC = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const W14 = 'http://schemas.microsoft.com/office/word/2010/wordml';
const W15 = 'http://schemas.microsoft.com/office/word/2012/wordml';
const CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const WML = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
const ZIP_DATE = new Date('2026-01-01T00:00:00Z');

/** Root namespace declarations, as Word writes them for `w14` and `w15` content. */
const ROOT_NS =
  `xmlns:w="${W}" xmlns:r="${R}" xmlns:mc="${MC}" xmlns:w14="${W14}" xmlns:w15="${W15}" ` +
  'mc:Ignorable="w14 w15"';

// ---------------------------------------------------------------------------------------------
// WordprocessingML snippets

let paragraphCounter = 0;
/** The next `w14:paraId`/`w14:textId` pair. Word keeps both below 0x80000000. */
function paragraphIds() {
  paragraphCounter += 1;
  const paraId = (0x1a2b0000 + paragraphCounter).toString(16).toUpperCase().padStart(8, '0');
  const textId = (0x3c4d0000 + paragraphCounter).toString(16).toUpperCase().padStart(8, '0');
  return `w14:paraId="${paraId}" w14:textId="${textId}"`;
}

const run = (text, rPr = '') =>
  `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const paragraph = (inner, pPr = '') =>
  `<w:p ${paragraphIds()}>${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${inner}</w:p>`;
const p = (text, pPr = '') => paragraph(run(text), pPr);

/** A content control. `properties` is the `w:sdtPr` content after `w:id`. */
const sdt = ({ alias = '', tag = '', id, properties = '' }, content) =>
  '<w:sdt><w:sdtPr>' +
  (alias ? `<w:alias w:val="${alias}"/>` : '') +
  (tag ? `<w:tag w:val="${tag}"/>` : '') +
  `<w:id w:val="${id}"/>` +
  properties +
  `</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;

const repeatingSection = (control, items) =>
  sdt({ ...control, properties: '<w15:repeatingSection/>' }, items);
const repeatingSectionItem = (id, content) =>
  sdt({ id, properties: '<w15:repeatingSectionItem/>' }, content);

const GRID = [3120, 3120, 3120];
const cell = (text, width, tcPr = '') =>
  `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>${tcPr}</w:tcPr>${p(text)}</w:tc>`;
const row = (texts, trPr = '') =>
  `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}` +
  texts.map((text, index) => cell(text, GRID[index])).join('') +
  '</w:tr>';
/** A row whose single cell spans the whole grid. */
const wideRow = (text) =>
  `<w:tr>${cell(
    text,
    GRID.reduce((sum, width) => sum + width, 0),
    `<w:gridSpan w:val="${GRID.length}"/>`
  )}</w:tr>`;

const borders =
  '<w:tblBorders>' +
  ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
    .map((edge) => `<w:${edge} w:val="single" w:sz="4" w:space="0" w:color="auto"/>`)
    .join('') +
  '</w:tblBorders>';

const table = (rows) =>
  '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/>' +
  borders +
  '<w:tblLook w:val="04A0" w:firstRow="1" w:lastRow="0" w:firstColumn="1" w:lastColumn="0" ' +
  'w:noHBand="0" w:noVBand="1"/></w:tblPr>' +
  `<w:tblGrid>${GRID.map((width) => `<w:gridCol w:w="${width}"/>`).join('')}</w:tblGrid>` +
  rows +
  '</w:tbl>';

const sectPr =
  '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>' +
  '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" ' +
  'w:footer="720" w:gutter="0"/><w:cols w:space="720"/></w:sectPr>';

// ---------------------------------------------------------------------------------------------
// Document body

const blockItem = repeatingSectionItem(
  1002,
  paragraph(
    run('Item name: ') +
      sdt(
        { alias: 'Item name', tag: 'itemName', id: 1003, properties: '<w:text/>' },
        run('First item')
      ) +
      run(' with a ') +
      '<w:bookmarkStart w:id="0" w:name="ItemNote"/>' +
      run('bookmarked note') +
      '<w:bookmarkEnd w:id="0"/>' +
      run('.')
  ) + p('Second paragraph of the item.')
);

const rowItem = repeatingSectionItem(
  1005,
  row(['Order 1', '2026-12-01', '100.00']) +
    wideRow('Customer: Fictional Customer Ltd.') +
    wideRow('Note: first line of the order note.')
);

const body =
  p('Repeating section fixture', '<w:jc w:val="center"/>') +
  p('Block-level section:') +
  repeatingSection({ alias: 'Items', tag: 'items', id: 1001 }, blockItem) +
  p('Row-level section:') +
  table(
    row(['Order', 'Date', 'Total'], '<w:tblHeader/>') +
      repeatingSection({ alias: 'Rows', tag: 'rows', id: 1004 }, rowItem)
  ) +
  p('End of the document.') +
  sectPr;

// ---------------------------------------------------------------------------------------------
// Package assembly

const files = {
  '[Content_Types].xml':
    `<Types xmlns="${CT}">` +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    `<Override PartName="/word/document.xml" ContentType="${WML}.document.main+xml"/>` +
    `<Override PartName="/word/styles.xml" ContentType="${WML}.styles+xml"/>` +
    `<Override PartName="/word/settings.xml" ContentType="${WML}.settings+xml"/>` +
    '</Types>',
  '_rels/.rels':
    `<Relationships xmlns="${REL}">` +
    `<Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/>` +
    '</Relationships>',
  'word/_rels/document.xml.rels':
    `<Relationships xmlns="${REL}">` +
    `<Relationship Id="rId1" Type="${R}/styles" Target="styles.xml"/>` +
    `<Relationship Id="rId2" Type="${R}/settings" Target="settings.xml"/>` +
    '</Relationships>',
  'word/styles.xml': `<w:styles xmlns:w="${W}"/>`,
  // Word 2013 and later (compatibility mode 15) is the version that edits repeating sections.
  'word/settings.xml':
    `<w:settings xmlns:w="${W}"><w:compat>` +
    '<w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>' +
    '</w:compat></w:settings>',
  'word/document.xml': `<w:document ${ROOT_NS}><w:body>${body}</w:body></w:document>`,
};

const entries = {};
for (const [name, xml] of Object.entries(files)) {
  entries[name] = [strToU8(XML_DECL + xml), { mtime: ZIP_DATE }];
}
const bytes = zipSync(entries, { level: 9 });

mkdirSync(OUT, { recursive: true });
const target = new URL('repeating-sections.docx', OUT);
writeFileSync(target, bytes);
console.log(`wrote ${fileURLToPath(target)} (${bytes.length} bytes)`);
