// A minimal DOCX for template tests: a body, and optional header and footer parts.

import { strToU8, zipSync } from 'fflate';
import { readOoxmlPackage, type OoxmlPackage } from '../../store/package/ooxml-package.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const W15 = 'http://schemas.microsoft.com/office/word/2012/wordml';
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const WML = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const NS = `xmlns:w="${W}" xmlns:r="${R}" xmlns:w15="${W15}"`;

export interface TemplateDocxParts {
  readonly body: string;
  readonly headers?: readonly string[];
  readonly footers?: readonly string[];
}

let nextControlId = 100;

/** A content control. `properties` goes after `w:id` in `w:sdtPr`. */
export function sdt(tag: string, content: string, properties = ''): string {
  nextControlId += 1;
  return (
    `<w:sdt><w:sdtPr><w:tag w:val="${tag}"/><w:id w:val="${nextControlId}"/>${properties}` +
    `</w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`
  );
}

export const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
export const p = (inner: string) => `<w:p>${inner}</w:p>`;
/** An inline plain text field control in its own paragraph. */
export const fieldParagraph = (path: string) => p(sdt(`dx:field:${path}`, run(path), '<w:text/>'));
export const cell = (inner: string, tcPr = '') =>
  `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/>${tcPr}</w:tcPr>${p(inner)}</w:tc>`;
export const tr = (...cells: string[]) => `<w:tr>${cells.join('')}</w:tr>`;
export const tbl = (rows: string) =>
  '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>' +
  '<w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>' +
  `${rows}</w:tbl>`;

export function templateDocxBytes({ body, headers = [], footers = [] }: TemplateDocxParts) {
  const files: Record<string, string> = {};
  const overrides: string[] = [];
  const relationships: string[] = [];
  const references: string[] = [];
  const add = (kind: 'header' | 'footer', xml: string, index: number) => {
    const name = `${kind}${index + 1}.xml`;
    const id = `rId${relationships.length + 1}`;
    const root = kind === 'header' ? 'hdr' : 'ftr';
    files[`word/${name}`] = `<w:${root} ${NS}>${xml}</w:${root}>`;
    overrides.push(`<Override PartName="/word/${name}" ContentType="${WML}.${kind}+xml"/>`);
    relationships.push(`<Relationship Id="${id}" Type="${R}/${kind}" Target="${name}"/>`);
    const variant = index === 0 ? 'default' : 'first';
    references.push(`<w:${kind}Reference w:type="${variant}" r:id="${id}"/>`);
  };
  headers.forEach((xml, index) => add('header', xml, index));
  footers.forEach((xml, index) => add('footer', xml, index));

  files['[Content_Types].xml'] =
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    `<Override PartName="/word/document.xml" ContentType="${WML}.document.main+xml"/>` +
    overrides.join('') +
    '</Types>';
  files['_rels/.rels'] =
    `<Relationships xmlns="${REL}">` +
    `<Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/>` +
    '</Relationships>';
  files['word/_rels/document.xml.rels'] =
    `<Relationships xmlns="${REL}">${relationships.join('')}</Relationships>`;
  files['word/document.xml'] =
    `<w:document ${NS}><w:body>${body}<w:sectPr>${references.join('')}</w:sectPr></w:body></w:document>`;

  const entries: Record<string, Uint8Array> = {};
  for (const [name, xml] of Object.entries(files)) entries[name] = strToU8(xml);
  return zipSync(entries);
}

export function templateDocx(parts: TemplateDocxParts): OoxmlPackage {
  const result = readOoxmlPackage(templateDocxBytes(parts));
  if (!result.ok) throw new Error(`package read failed: ${result.reason}`);
  return result.package;
}
