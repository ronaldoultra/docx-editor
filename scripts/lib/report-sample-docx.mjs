// WordprocessingML helpers for the report sample templates of `scripts/create-report-samples.mjs`.
//
// The helpers copy the markup that Word writes for content controls, tables, and complex
// fields. A writer numbers its paragraph ids and control ids from fixed bases, so the output is
// deterministic: a rerun changes no bytes unless a script changes.

import { strToU8, zipSync } from 'fflate';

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

export const BOLD = '<w:b/><w:bCs/>';
export const ITALIC = '<w:i/><w:iCs/>';
export const RIGHT = '<w:jc w:val="right"/>';
export const CENTER = '<w:jc w:val="center"/>';

/** Round to cents, as the sample data stores money. */
export const round2 = (value) => Math.round(value * 100) / 100;

export const escapeText = (text) =>
  text.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('>', '&gt;');

/**
 * A writer of document markup. `ids` gives the first `w14:paraId`, `w14:textId`, and `w:id`.
 * Word keeps paragraph ids below 0x80000000 and writes control ids as signed 32-bit decimals.
 */
export function createDocxWriter(ids) {
  let paragraphCount = 0;
  let controlCount = ids.control;

  const run = (text, rPr = '') =>
    `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}` +
    `<w:t xml:space="preserve">${escapeText(text)}</w:t></w:r>`;

  const tab = (rPr = '') => `<w:r>${rPr ? `<w:rPr>${rPr}</w:rPr>` : ''}<w:tab/></w:r>`;

  function paragraph(inner, pPr = '') {
    paragraphCount += 1;
    const paraId = (ids.paragraph + paragraphCount).toString(16).toUpperCase().padStart(8, '0');
    const textId = (ids.text + paragraphCount).toString(16).toUpperCase().padStart(8, '0');
    return (
      `<w:p w14:paraId="${paraId}" w14:textId="${textId}">` +
      `${pPr ? `<w:pPr>${pPr}</w:pPr>` : ''}${inner}</w:p>`
    );
  }

  /** A content control. Its alias is its tag. `properties` follows `w:id` in `w:sdtPr`. */
  function sdt(tag, content, properties = '') {
    controlCount += 1;
    return (
      '<w:sdt><w:sdtPr>' +
      `<w:alias w:val="${escapeText(tag)}"/><w:tag w:val="${escapeText(tag)}"/>` +
      `<w:id w:val="${controlCount}"/>${properties}` +
      `</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`
    );
  }

  /** An inline plain text `dx:field` control. Its text shows the path in brackets. */
  const field = (path, rPr = '') => sdt(`dx:field:${path}`, run(`[${path}]`, rPr), '<w:text/>');

  /** A rich text control around rows, blocks, or runs, such as `dx:list:...` or `dx:if:...`. */
  const block = (tag, content) => sdt(tag, content);

  /** A complex field, as Word writes `PAGE` and `NUMPAGES`. */
  function complexField(instruction, cached, rPr = '') {
    const props = rPr ? `<w:rPr>${rPr}</w:rPr>` : '';
    return (
      `<w:r>${props}<w:fldChar w:fldCharType="begin"/></w:r>` +
      `<w:r>${props}<w:instrText xml:space="preserve"> ${instruction} </w:instrText></w:r>` +
      `<w:r>${props}<w:fldChar w:fldCharType="separate"/></w:r>` +
      run(cached, rPr) +
      `<w:r>${props}<w:fldChar w:fldCharType="end"/></w:r>`
    );
  }

  /**
   * A cell. `content` is the content of one paragraph, or an array with one entry for each
   * paragraph. `span` is its `w:gridSpan`.
   */
  function cell(grid, column, content, { span = 1, pPr = '', tcPr = '' } = {}) {
    const width = grid.slice(column, column + span).reduce((sum, value) => sum + value, 0);
    const paragraphs = Array.isArray(content) ? content : [content];
    return (
      `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>` +
      (span > 1 ? `<w:gridSpan w:val="${span}"/>` : '') +
      tcPr +
      `</w:tcPr>${paragraphs.map((inner) => paragraph(inner, pPr)).join('')}</w:tc>`
    );
  }

  /** A row. Each cell spec is `[content, options]`; the columns advance by span. */
  function tableRow(grid, cells, trPr = '') {
    let column = 0;
    const parts = cells.map(([content, options = {}]) => {
      const xml = cell(grid, column, content, options);
      column += options.span ?? 1;
      return xml;
    });
    if (column !== grid.length) throw new Error(`row covers ${column} of ${grid.length} columns`);
    return `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}${parts.join('')}</w:tr>`;
  }

  /**
   * A fixed-layout table as wide as the sum of `grid`. `border` is a border color, or null for
   * a table with no borders. `margin` is the left and right cell margin in twips.
   */
  function table(grid, rows, { border = null, margin = 57 } = {}) {
    const width = grid.reduce((sum, value) => sum + value, 0);
    const edges = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'];
    const borders = edges
      .map((edge) =>
        border
          ? `<w:${edge} w:val="single" w:sz="4" w:space="0" w:color="${border}"/>`
          : `<w:${edge} w:val="nil"/>`
      )
      .join('');
    return (
      `<w:tbl><w:tblPr><w:tblW w:w="${width}" w:type="dxa"/>` +
      `<w:tblBorders>${borders}</w:tblBorders>` +
      '<w:tblLayout w:type="fixed"/>' +
      `<w:tblCellMar><w:left w:w="${margin}" w:type="dxa"/>` +
      `<w:right w:w="${margin}" w:type="dxa"/></w:tblCellMar>` +
      '<w:tblLook w:val="0000" w:firstRow="0" w:lastRow="0" w:firstColumn="0" ' +
      'w:lastColumn="0" w:noHBand="1" w:noVBand="1"/></w:tblPr>' +
      `<w:tblGrid>${grid.map((value) => `<w:gridCol w:w="${value}"/>`).join('')}</w:tblGrid>` +
      rows +
      '</w:tbl>'
    );
  }

  return { run, tab, paragraph, sdt, field, block, complexField, cell, tableRow, table };
}

/** The `w:sectPr` of a section with one default header (`rId3`). Sizes are in twips. */
export function sectionProperties({ width, height, landscape = false, margins }) {
  const { top, right, bottom, left, header, footer } = margins;
  return (
    '<w:sectPr><w:headerReference w:type="default" r:id="rId3"/>' +
    `<w:pgSz w:w="${width}" w:h="${height}"${landscape ? ' w:orient="landscape"' : ''}/>` +
    `<w:pgMar w:top="${top}" w:right="${right}" w:bottom="${bottom}" w:left="${left}" ` +
    `w:header="${header}" w:footer="${footer}" w:gutter="0"/><w:cols w:space="720"/></w:sectPr>`
  );
}

/**
 * Zip a DOCX package with one body, one default header, and document defaults of `font` at
 * `halfPoints` size. Compatibility mode 15 (Word 2013 and later) edits repeating sections.
 */
export function packageDocx({ body, header, font, halfPoints }) {
  const styles =
    `<w:styles xmlns:w="${W}"><w:docDefaults><w:rPrDefault><w:rPr>` +
    `<w:rFonts w:ascii="${font}" w:hAnsi="${font}" w:eastAsia="${font}" w:cs="${font}"/>` +
    `<w:sz w:val="${halfPoints}"/><w:szCs w:val="${halfPoints}"/>` +
    '<w:lang w:val="pt-BR" w:eastAsia="en-US" w:bidi="ar-SA"/>' +
    '</w:rPr></w:rPrDefault><w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" ' +
    'w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>' +
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/>' +
    '<w:qFormat/></w:style></w:styles>';

  const files = {
    '[Content_Types].xml':
      `<Types xmlns="${CT}">` +
      '<Default Extension="rels" ' +
      'ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      `<Override PartName="/word/document.xml" ContentType="${WML}.document.main+xml"/>` +
      `<Override PartName="/word/styles.xml" ContentType="${WML}.styles+xml"/>` +
      `<Override PartName="/word/settings.xml" ContentType="${WML}.settings+xml"/>` +
      `<Override PartName="/word/header1.xml" ContentType="${WML}.header+xml"/>` +
      '</Types>',
    '_rels/.rels':
      `<Relationships xmlns="${REL}">` +
      `<Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/>` +
      '</Relationships>',
    'word/_rels/document.xml.rels':
      `<Relationships xmlns="${REL}">` +
      `<Relationship Id="rId1" Type="${R}/styles" Target="styles.xml"/>` +
      `<Relationship Id="rId2" Type="${R}/settings" Target="settings.xml"/>` +
      `<Relationship Id="rId3" Type="${R}/header" Target="header1.xml"/>` +
      '</Relationships>',
    'word/styles.xml': styles,
    'word/settings.xml':
      `<w:settings xmlns:w="${W}"><w:compat>` +
      '<w:compatSetting w:name="compatibilityMode" ' +
      'w:uri="http://schemas.microsoft.com/office/word" w:val="15"/>' +
      '</w:compat></w:settings>',
    'word/document.xml': `<w:document ${ROOT_NS}><w:body>${body}</w:body></w:document>`,
    'word/header1.xml': `<w:hdr ${ROOT_NS}>${header}</w:hdr>`,
  };

  const entries = {};
  for (const [name, xml] of Object.entries(files)) {
    entries[name] = [strToU8(XML_DECL + xml), { mtime: ZIP_DATE }];
  }
  return zipSync(entries, { level: 9 });
}
