// A small report template designed with the three wrap paths of `report-template-designer`
// §1.1–§1.3: a block condition, a row band with a nested band, and a picture control. Shared by
// the round-trip test and by the manual check that Word opens the saved file without a repair.

import { strToU8, zipSync } from 'fflate';
import {
  readOoxmlPackage,
  writeOoxmlPackage,
  type OoxmlPackage,
} from '../../package/ooxml-package.ts';
import type { OoxmlNode, OoxmlPart } from '../../package/ooxml-tree.ts';
import { TreePackageStore } from '../../store/tree-package-store.ts';
import type { TreeDocOp } from '../../store/tree-op-types.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
export const DOCUMENT = '/word/document.xml';

/** A valid 1×1 PNG, so Word renders the picture rather than a broken-image box. */
const PNG = Uint8Array.from(
  atob(
    'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=='
  ),
  (char) => char.charCodeAt(0)
);

const p = (text: string) => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const tc = (text: string) =>
  `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${p(text)}</w:tc>`;
const tr = (text: string) => `<w:tr>${tc(text)}${tc(`${text} value`)}</w:tr>`;
const borders =
  '<w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/>' +
  '<w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/>' +
  '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/>' +
  '<w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/>' +
  '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/>' +
  '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="auto"/></w:tblBorders>';
const table =
  `<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/>${borders}</w:tblPr>` +
  '<w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>' +
  ['Header', 'Day', 'Sale 1', 'Sale 2', 'Day total', 'Note', 'Grand total'].map(tr).join('') +
  '</w:tbl>';
const picture =
  '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
  '<wp:extent cx="457200" cy="457200"/><wp:docPr id="1" name="Logo"/>' +
  `<a:graphic><a:graphicData uri="${PIC}"><pic:pic><pic:nvPicPr>` +
  '<pic:cNvPr id="0" name="logo.png"/><pic:cNvPicPr/></pic:nvPicPr>' +
  '<pic:blipFill><a:blip r:embed="rId2"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
  '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="457200" cy="457200"/></a:xfrm>' +
  '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr></pic:pic></a:graphicData>' +
  '</a:graphic></wp:inline></w:drawing></w:r>';
/** An inline control the file already has, with `w:id` 1, so a fresh id must not take it. */
const existingControl =
  '<w:p><w:sdt><w:sdtPr><w:alias w:val="Company"/><w:tag w:val="dx:field:company"/>' +
  '<w:id w:val="1"/><w:text/></w:sdtPr><w:sdtContent><w:r><w:t>ACME</w:t></w:r>' +
  '</w:sdtContent></w:sdt></w:p>';

const BODY =
  p('Sales report') +
  existingControl +
  `<w:p>${picture}</w:p>` +
  p('A discount applies.') +
  p('It is shown only when hasDiscount is true.') +
  table +
  p('End of report.');

/** The template before any wrap. */
export function wrapTemplatePackage(): OoxmlPackage {
  const WML = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  const files: Record<string, string> = {
    '[Content_Types].xml':
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
      '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
      '<Default Extension="xml" ContentType="application/xml"/>' +
      '<Default Extension="png" ContentType="image/png"/>' +
      `<Override PartName="/word/document.xml" ContentType="${WML}.document.main+xml"/></Types>`,
    '_rels/.rels':
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      `<Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/>` +
      '</Relationships>',
    'word/_rels/document.xml.rels':
      '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      `<Relationship Id="rId2" Type="${R}/image" Target="media/image1.png"/></Relationships>`,
    'word/document.xml':
      '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      `<w:document xmlns:w="${W}" xmlns:r="${R}" xmlns:wp="${WP}" xmlns:a="${A}" ` +
      `xmlns:pic="${PIC}"><w:body>${BODY}<w:sectPr><w:pgSz w:w="11906" w:h="16838"/>` +
      '<w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="708" ' +
      'w:footer="708" w:gutter="0"/></w:sectPr></w:body></w:document>',
  };
  const entries: Record<string, Uint8Array> = { 'word/media/image1.png': PNG };
  for (const [name, xml] of Object.entries(files)) entries[name] = strToU8(xml);
  const result = readOoxmlPackage(zipSync(entries));
  if (!result.ok) throw new Error(`package read failed: ${result.reason}`);
  return result.package;
}

export const textOf = (node: OoxmlNode): string =>
  node.kind === 'textValue' ? node.value : node.children.map(textOf).join('');

export function findAll(
  node: OoxmlNode,
  kind: OoxmlNode['kind'],
  found: OoxmlNode[] = []
): OoxmlNode[] {
  if (node.kind === kind) found.push(node);
  if (node.kind !== 'textValue') for (const child of node.children) findAll(child, kind, found);
  return found;
}

const paragraph = (part: OoxmlPart, text: string): OoxmlNode =>
  findAll(part.root, 'paragraph').find((node) => textOf(node) === text)!;

/** The row whose first cell reads `text`. */
export const rowOf = (part: OoxmlPart, text: string): OoxmlNode =>
  findAll(part.root, 'tableRow').find((node) => textOf(findAll(node, 'tableCell')[0]!) === text)!;

/** The four wraps, in the order a designer would make them. Each reads the current tree. */
const DESIGN: readonly ((part: OoxmlPart) => TreeDocOp)[] = [
  (part) => ({
    op: 'wrapBlocksInContentControl',
    firstBlockId: paragraph(part, 'A discount applies.').id,
    lastBlockId: paragraph(part, 'It is shown only when hasDiscount is true.').id,
    tag: 'dx:if:hasDiscount',
    alias: 'If hasDiscount',
  }),
  (part) => ({
    op: 'wrapRowsInContentControl',
    tableId: findAll(part.root, 'table')[0]!.id,
    firstRowId: rowOf(part, 'Day').id,
    lastRowId: rowOf(part, 'Note').id,
    tag: 'dx:list:dias',
    alias: 'List dias',
  }),
  (part) => ({
    op: 'wrapRowsInContentControl',
    tableId: findAll(part.root, 'table')[0]!.id,
    firstRowId: rowOf(part, 'Sale 1').id,
    lastRowId: rowOf(part, 'Sale 2').id,
    tag: 'dx:list:vendas',
    alias: 'List vendas',
  }),
  (part) => ({
    op: 'insertContentControl',
    paragraphId: findAll(part.root, 'paragraph').find(
      (node) => findAll(node, 'drawing').length > 0
    )!.id,
    start: 0,
    end: 1,
    type: 'picture',
    tag: 'dx:image:logo',
    alias: 'Image logo',
  }),
];

/** The designed template: each wrap is its own transaction, as a person makes them. */
export function designWrapTemplate(): TreePackageStore {
  const pkg = wrapTemplatePackage();
  const store = new TreePackageStore(pkg, pkg.parts.get(DOCUMENT)!);
  for (const step of DESIGN) {
    const result = store.transact({ kind: 'body' }, (ctx) => {
      ctx.apply(step(store.bodyStore().part));
    });
    if (!result.ok) throw new Error(`design step refused: ${result.reason}`);
  }
  return store;
}

/** The designed template, saved. */
export function savedWrapTemplate(): Uint8Array {
  return writeOoxmlPackage(designWrapTemplate().currentPackage());
}
