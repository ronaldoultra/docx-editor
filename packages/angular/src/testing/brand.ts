// Client brand fixtures for the Angular specs. Not part of the package build.
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import type { DocxBrand } from '@docx-editor.dev/core/contracts/editor';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import {
  canonicalOoxmlFingerprint,
  readOoxmlPackage,
  type OoxmlPackage,
} from '@docx-editor.dev/core/store';

/** A brand with the id `id`, a header, and a footer. */
export function sampleBrand(id: string, overrides: Partial<DocxBrand> = {}): DocxBrand {
  return {
    id,
    name: `Brand ${id.toUpperCase()}`,
    colors: { primary: '1F3A5F' },
    fonts: { headings: 'Cambria', body: 'Arial' },
    header: { lines: [`Header ${id}`] },
    footer: { lines: [`Footer ${id}`] },
    ...overrides,
  };
}

/** The XML fingerprint of each part of a package whose name matches `pattern`. */
export function partXml(pkg: OoxmlPackage, pattern: RegExp): string[] {
  const xml: string[] = [];
  for (const [name, part] of pkg.parts) {
    if (pattern.test(name)) xml.push(canonicalOoxmlFingerprint(part));
  }
  return xml;
}

const FURNITURE = /^\/?word\/(header|footer)\d*\.xml$/u;

/** The brand content control tags of a package's headers and footers. */
export function packageBrandTags(pkg: OoxmlPackage): string[] {
  const tags: string[] = [];
  for (const xml of partXml(pkg, FURNITURE)) {
    for (const match of xml.matchAll(/docx-brand:[a-z0-9-]+/gu)) tags.push(match[0]);
  }
  return tags;
}

/** The brand tags of an editor's current document. */
export function editorBrandTags(editor: DocxEditorInstance): string[] {
  return packageBrandTags(editor.surface!.session.currentPackage());
}

/** The brand tags of DOCX bytes. */
export function bytesBrandTags(bytes: Uint8Array): string[] {
  const read = readOoxmlPackage(bytes);
  if (!read.ok) throw new Error('unreadable package');
  return packageBrandTags(read.package);
}

/** A 1 by 1 PNG image. */
export const PNG_1X1: Uint8Array = Uint8Array.from(
  atob(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNkYPhfDwAChwGA60e6kgAAAABJRU5ErkJggg=='
  ),
  (char) => char.charCodeAt(0)
);

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG_REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
const WML = 'application/vnd.openxmlformats-officedocument.wordprocessingml';

/** DOCX bytes whose default header holds the paragraph `headerText`. */
export function headerDocx(headerText: string): Uint8Array {
  return zipSync({
    '[Content_Types].xml': strToU8(
      `<Types xmlns="${CT}">` +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        `<Override PartName="/word/document.xml" ContentType="${WML}.document.main+xml"/>` +
        `<Override PartName="/word/header1.xml" ContentType="${WML}.header+xml"/>` +
        '</Types>'
    ),
    '_rels/.rels': strToU8(
      `<Relationships xmlns="${PKG_REL}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`
    ),
    'word/_rels/document.xml.rels': strToU8(
      `<Relationships xmlns="${PKG_REL}"><Relationship Id="rIdH1" Type="${R}/header" Target="header1.xml"/></Relationships>`
    ),
    'word/document.xml': strToU8(
      `<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body><w:p><w:r><w:t>Body</w:t></w:r></w:p>` +
        '<w:sectPr><w:headerReference w:type="default" r:id="rIdH1"/>' +
        '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/>' +
        '</w:sectPr></w:body></w:document>'
    ),
    'word/header1.xml': strToU8(
      `<w:hdr xmlns:w="${W}" xmlns:r="${R}"><w:p><w:r><w:t>${headerText}</w:t></w:r></w:p></w:hdr>`
    ),
  });
}

/** The XML text of each entry of DOCX bytes whose name matches `pattern`, joined. */
export function bytesXml(bytes: Uint8Array, pattern: RegExp): string {
  const entries = unzipSync(bytes);
  return Object.keys(entries)
    .filter((name) => pattern.test(name))
    .map((name) => strFromU8(entries[name]!))
    .join('');
}
