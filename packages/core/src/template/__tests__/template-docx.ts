// A minimal DOCX for template tests: a body, and optional header and footer parts.

import { strToU8, zipSync } from 'fflate';
import { readOoxmlPackage, type OoxmlPackage } from '../../store/package/ooxml-package.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const W15 = 'http://schemas.microsoft.com/office/word/2012/wordml';
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const WML = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const NS = `xmlns:w="${W}" xmlns:r="${R}" xmlns:w15="${W15}" xmlns:wp="${WP}"`;

export interface TemplateDocxParts {
  readonly body: string;
  readonly headers?: readonly string[];
  readonly footers?: readonly string[];
  /** A PNG at `word/media/image1.png`, related as `rIdImage` from the main document. */
  readonly image?: Uint8Array;
}

let nextControlId = 100;

/** An XML attribute value: a comparison tag such as `dx:if:a="B"` holds quotes. */
const attribute = (value: string) =>
  value.replaceAll('&', '&amp;').replaceAll('<', '&lt;').replaceAll('"', '&quot;');

/** A content control. `properties` goes after `w:id` in `w:sdtPr`. */
export function sdt(tag: string, content: string, properties = ''): string {
  nextControlId += 1;
  return (
    `<w:sdt><w:sdtPr><w:tag w:val="${attribute(tag)}"/><w:id w:val="${nextControlId}"/>${properties}` +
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

/** The relationship id of the `image` of `templateDocxBytes`. */
export const IMAGE_REL_ID = 'rIdImage';

const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';

/** A run with an inline picture of `IMAGE_REL_ID`, 1 inch square. */
export function pictureRun(): string {
  const size = 'cx="914400" cy="914400"';
  return (
    `<w:r><w:drawing><wp:inline><wp:extent ${size}/><wp:docPr id="1" name="Picture 1"/>` +
    `<a:graphic xmlns:a="${A}"><a:graphicData uri="${PIC}"><pic:pic xmlns:pic="${PIC}">` +
    '<pic:nvPicPr><pic:cNvPr id="0" name="image1.png"/><pic:cNvPicPr/></pic:nvPicPr>' +
    `<pic:blipFill><a:blip r:embed="${IMAGE_REL_ID}"/><a:stretch><a:fillRect/></a:stretch>` +
    `</pic:blipFill><pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext ${size}/></a:xfrm>` +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData>' +
    '</a:graphic></wp:inline></w:drawing></w:r>'
  );
}

/**
 * The signature and header of a PNG, `width` pixels wide and 1 high. The store checks the
 * signature and the header of an image, not its pixels, so this is enough for fill tests.
 */
export function pngHeader(width: number): Uint8Array {
  const bytes = new Uint8Array(45);
  bytes.set([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a], 0);
  bytes.set([0, 0, 0, 13, 0x49, 0x48, 0x44, 0x52], 8);
  new DataView(bytes.buffer).setUint32(16, width);
  new DataView(bytes.buffer).setUint32(20, 1);
  bytes.set([8, 2, 0, 0, 0], 24);
  bytes.set([0, 0, 0, 0, 0x49, 0x45, 0x4e, 0x44, 0xae, 0x42, 0x60, 0x82], 33);
  return bytes;
}

export function templateDocxBytes({ body, headers = [], footers = [], image }: TemplateDocxParts) {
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
  if (image) {
    relationships.push(
      `<Relationship Id="${IMAGE_REL_ID}" Type="${R}/image" Target="media/image1.png"/>`
    );
  }
  headers.forEach((xml, index) => add('header', xml, index));
  footers.forEach((xml, index) => add('footer', xml, index));

  files['[Content_Types].xml'] =
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Default Extension="png" ContentType="image/png"/>' +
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
  if (image) entries['word/media/image1.png'] = image;
  return zipSync(entries);
}

export function templateDocx(parts: TemplateDocxParts): OoxmlPackage {
  const result = readOoxmlPackage(templateDocxBytes(parts));
  if (!result.ok) throw new Error(`package read failed: ${result.reason}`);
  return result.package;
}
