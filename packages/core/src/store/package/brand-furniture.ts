// Client brand furniture: the brand content of the `default` header and footer of each
// section, as one block content control tagged `docx-brand:<id>` (design D3), with the logo
// as an inline picture (design D4) and the page number fields.
//
// The header content control is the first block of the header and the footer content control
// the last block of the footer. A replace writes the new content where the old content
// control was. Other content in the header and footer stays. The logo is one media part,
// `word/media/brand-<hash>.<ext>`, with one relationship from each header that shows it.
//
// Security: text and alternative text go through the XML text and attribute escapes; colors
// and sizes are validated numbers and hex values; the relationship targets are engine names.
import type { OoxmlElement, OoxmlNode, OoxmlPart } from './ooxml-tree.ts';
import type { OoxmlPackage } from './ooxml-package.ts';
import { withPart } from './ooxml-package.ts';
import {
  DRAWINGML_MAIN_NAMESPACE_URI,
  PIC_GRAPHIC_DATA_URI,
  PIC_NAMESPACE_URI,
  RELATIONSHIPS_NAMESPACE_URI,
  WML_NAMESPACE_URI,
  WP_NAMESPACE_URI,
} from './ooxml-shared.ts';
import { insertChildren, removeNode, replaceChildren } from './ooxml-edit.ts';
import { IMAGE_RELATIONSHIP_TYPE, resolveRelationship } from './relationships.ts';
import { withRelationship, withRelationshipsPartFor } from './package-edit.ts';
import {
  allocateDrawingPropertyId,
  removeOwnerRelationship,
  withBinaryPart,
  withoutUnreferencedImagePart,
} from './drawing-package-edit.ts';
import { sha256FontBytes } from './sha256.ts';
import { escapeXml, escapeXmlAttribute } from './sinks.ts';
import { attributeValue, childNamed, elementChildren, parsedFragment } from './brand-xml.ts';
import type {
  PackageBrandFurniture,
  PackageBrandLogo,
  PackageBrandWrite,
} from './brand-validate.ts';
import type { HeaderFooterKind } from './hf-references.ts';

const W = WML_NAMESPACE_URI;
/** The tag prefix that marks a brand content control. */
export const BRAND_TAG_PREFIX = 'docx-brand:';
const BRAND_MEDIA_PREFIX = '/word/media/brand-';
/** Cap on the nodes a relationship reference walk visits in one part. */
const MAX_WALK_NODES = 200_000;
const EMU_PER_POINT = 12_700;
/** Letter paper with one-inch margins, when a section states no page size. */
const DEFAULT_CONTENT_WIDTH_TWIPS = 9_360;
const MAX_CONTENT_WIDTH_TWIPS = 31_680;

const MIME_EXTENSION = { 'image/png': 'png', 'image/jpeg': 'jpeg' } as const;

/** The brand tag of a block, when it is a brand content control. */
export function brandTagOf(node: OoxmlNode): string | null {
  if (node.kind === 'textValue' || node.namespaceUri !== W || node.localName !== 'sdt') return null;
  const properties = childNamed(node, W, 'sdtPr');
  const tag = properties ? childNamed(properties, W, 'tag') : null;
  const value = tag ? attributeValue(tag, 'val') : undefined;
  return value?.startsWith(BRAND_TAG_PREFIX) ? value : null;
}

/** Whether a part is a header or footer story. */
export function isFurniturePart(part: OoxmlPart): boolean {
  return (
    part.root.namespaceUri === W && (part.root.localName === 'hdr' || part.root.localName === 'ftr')
  );
}

function referencesRelationship(part: OoxmlPart, relationshipId: string): boolean {
  const stack: OoxmlElement[] = [part.root];
  let visited = 0;
  while (stack.length > 0 && visited++ < MAX_WALK_NODES) {
    const node = stack.pop()!;
    for (const attribute of node.attributes)
      if (
        attribute.namespaceUri === RELATIONSHIPS_NAMESPACE_URI &&
        attribute.value === relationshipId
      )
        return true;
    for (const child of elementChildren(node)) stack.push(child);
  }
  // A part too large to walk keeps its relationships.
  return visited >= MAX_WALK_NODES;
}

/** The result of removing the brand blocks of one part. */
export interface BrandBlocksRemoval {
  readonly pkg: OoxmlPackage;
  /** The index of the first removed block, or null when the part had none. */
  readonly index: number | null;
  /** Brand media parts the part no longer relates. */
  readonly media: readonly string[];
}

/** Removes every brand content control at the top level of a header or footer part. */
export function withoutBrandBlocks(pkg: OoxmlPackage, partName: string): BrandBlocksRemoval | null {
  let next = pkg;
  let index: number | null = null;
  for (;;) {
    const part = next.parts.get(partName);
    if (!part) return null;
    const position = part.root.children.findIndex((child) => brandTagOf(child) !== null);
    if (position === -1) break;
    index ??= position;
    const removed = removeNode(part, part.root.children[position]!.id);
    if (!removed.ok) return null;
    next = withPart(next, removed.part);
  }
  const media: string[] = [];
  const part = next.parts.get(partName)!;
  for (const record of next.relationships.get(partName) ?? []) {
    if (record.type !== IMAGE_RELATIONSHIP_TYPE) continue;
    const resolved = resolveRelationship(record);
    if (resolved.mode !== 'Internal' || !resolved.target.ok) continue;
    if (!resolved.target.partName.startsWith(BRAND_MEDIA_PREFIX)) continue;
    if (referencesRelationship(part, record.id)) continue;
    const dropped = removeOwnerRelationship(next, partName, record.id);
    if (!dropped) return null;
    next = dropped;
    media.push(resolved.target.partName);
  }
  return { pkg: next, index, media };
}

/** Removes brand media parts that nothing references any more. */
export function withoutUnusedBrandMedia(pkg: OoxmlPackage, media: Iterable<string>): OoxmlPackage {
  let next = pkg;
  for (const name of new Set(media)) next = withoutUnreferencedImagePart(next, name);
  return next;
}

/** Adds the logo media part, once for any number of headers. */
export function withBrandMedia(
  pkg: OoxmlPackage,
  logo: PackageBrandLogo
): { readonly pkg: OoxmlPackage; readonly partName: string } {
  // The digest reads `sha256:<hex>`; the part name takes hex digits only.
  const hash = sha256FontBytes(logo.bytes)
    .replace(/^sha256:/u, '')
    .replace(/[^0-9a-f]/giu, '')
    .slice(0, 16)
    .toLowerCase();
  const partName = `${BRAND_MEDIA_PREFIX}${hash}.${MIME_EXTENSION[logo.mime]}`;
  return { pkg: withBinaryPart(pkg, partName, logo.bytes, logo.mime), partName };
}

/** The content width in twips of a section, from its `w:pgSz` and `w:pgMar`. */
export function contentWidthTwips(sectPr: OoxmlElement | null): number {
  const twips = (node: OoxmlElement | null, name: string): number | null => {
    const raw = node ? attributeValue(node, name) : undefined;
    if (raw === undefined || !/^\d{1,6}$/u.test(raw)) return null;
    return Number(raw);
  };
  const size = sectPr ? childNamed(sectPr, W, 'pgSz') : null;
  const margins = sectPr ? childNamed(sectPr, W, 'pgMar') : null;
  const page = twips(size, 'w');
  if (page === null) return DEFAULT_CONTENT_WIDTH_TWIPS;
  const width =
    page -
    (twips(margins, 'left') ?? 1440) -
    (twips(margins, 'right') ?? 1440) -
    (twips(margins, 'gutter') ?? 0);
  return Math.min(MAX_CONTENT_WIDTH_TWIPS, Math.max(720, width));
}

// ─── Markup ──────────────────────────────────────────────────────────────────

interface ParagraphSpec {
  readonly jc: 'left' | 'center' | 'right';
  readonly rightTabTwips?: number;
  readonly border?: 'top' | 'bottom';
  readonly runs: readonly string[];
}

function textRun(text: string, colorHex: string | null): string {
  const properties = colorHex
    ? `<w:rPr><w:color w:val="${escapeXmlAttribute(colorHex)}"/></w:rPr>`
    : '';
  return `<w:r>${properties}<w:t xml:space="preserve">${escapeXml(text)}</w:t></w:r>`;
}

const TAB_RUN = '<w:r><w:tab/></w:r>';

function fieldRuns(instruction: 'PAGE' | 'NUMPAGES', colorHex: string | null): string[] {
  const properties = colorHex
    ? `<w:rPr><w:color w:val="${escapeXmlAttribute(colorHex)}"/></w:rPr>`
    : '';
  const run = (inner: string) => `<w:r>${properties}${inner}</w:r>`;
  return [
    run('<w:fldChar w:fldCharType="begin"/>'),
    run(`<w:instrText xml:space="preserve"> ${instruction} </w:instrText>`),
    run('<w:fldChar w:fldCharType="separate"/>'),
    run('<w:t>1</w:t>'),
    run('<w:fldChar w:fldCharType="end"/>'),
  ];
}

function logoRun(logo: PackageBrandLogo, relationshipId: string, docPrId: number): string {
  const cx = Math.round(logo.widthPt * EMU_PER_POINT);
  const cy = Math.round(logo.heightPt * EMU_PER_POINT);
  const alt = escapeXmlAttribute(logo.altText);
  return (
    '<w:r><w:rPr><w:noProof/></w:rPr><w:drawing>' +
    '<wp:inline distT="0" distB="0" distL="0" distR="0">' +
    `<wp:extent cx="${cx}" cy="${cy}"/><wp:effectExtent l="0" t="0" r="0" b="0"/>` +
    `<wp:docPr id="${docPrId}" name="Brand logo" descr="${alt}"/>` +
    '<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>' +
    `<a:graphic><a:graphicData uri="${PIC_GRAPHIC_DATA_URI}"><pic:pic>` +
    `<pic:nvPicPr><pic:cNvPr id="0" name="Brand logo" descr="${alt}"/><pic:cNvPicPr/></pic:nvPicPr>` +
    `<pic:blipFill><a:blip r:embed="${escapeXmlAttribute(relationshipId)}"/>` +
    '<a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
    `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>` +
    '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>' +
    '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>'
  );
}

function paragraphXml(spec: ParagraphSpec, ruleHex: string): string {
  const border = spec.border
    ? `<w:pBdr><w:${spec.border} w:val="single" w:sz="6" w:space="1" w:color="${escapeXmlAttribute(ruleHex)}"/></w:pBdr>`
    : '';
  const tabs =
    spec.rightTabTwips === undefined
      ? ''
      : `<w:tabs><w:tab w:val="right" w:pos="${spec.rightTabTwips}"/></w:tabs>`;
  return (
    `<w:p><w:pPr>${border}${tabs}<w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="auto"/>` +
    `<w:jc w:val="${spec.jc}"/></w:pPr>${spec.runs.join('')}</w:p>`
  );
}

/** The placed logo of one header: its relationship and drawing id. */
export interface PlacedLogo {
  readonly logo: PackageBrandLogo;
  readonly relationshipId: string;
  readonly docPrId: number;
}

/**
 * The paragraphs of one brand block. With a logo at the left or right and text, the first
 * line shares the logo paragraph across a right tab stop at the content width, and the other
 * lines follow on the side opposite the logo. Otherwise each line is a paragraph with the
 * brand alignment.
 */
function paragraphSpecs(
  kind: HeaderFooterKind,
  furniture: PackageBrandFurniture | null,
  logo: PlacedLogo | null,
  colorHex: string | null,
  widthTwips: number
): ParagraphSpec[] {
  const lines = furniture?.lines ?? [];
  const align = furniture?.align ?? 'left';
  const specs: ParagraphSpec[] = [];
  let rest = lines;
  if (logo) {
    const drawing = logoRun(logo.logo, logo.relationshipId, logo.docPrId);
    const placement = logo.logo.placement;
    if (placement === 'header-center' || lines.length === 0) {
      const jc =
        placement === 'header-center' ? 'center' : placement === 'header-right' ? 'right' : 'left';
      specs.push({ jc, runs: [drawing] });
    } else {
      const first = textRun(lines[0]!, colorHex);
      const runs =
        placement === 'header-left' ? [drawing, TAB_RUN, first] : [first, TAB_RUN, drawing];
      specs.push({ jc: 'left', rightTabTwips: widthTwips, runs });
      rest = lines.slice(1);
      const side = placement === 'header-left' ? 'right' : 'left';
      for (const line of rest) specs.push({ jc: side, runs: [textRun(line, colorHex)] });
      rest = [];
    }
  }
  for (const line of rest) specs.push({ jc: align, runs: [textRun(line, colorHex)] });
  const pageNumber = furniture?.pageNumber ?? 'none';
  if (pageNumber !== 'none') {
    let runs = fieldRuns('PAGE', colorHex);
    if (pageNumber === 'page-of-pages')
      runs = runs.concat(textRun(' / ', colorHex), fieldRuns('NUMPAGES', colorHex));
    specs.push({ jc: align, runs });
  }
  if (furniture?.rule && specs.length > 0) {
    const at = kind === 'header' ? specs.length - 1 : 0;
    specs[at] = { ...specs[at]!, border: kind === 'header' ? 'bottom' : 'top' };
  }
  return specs;
}

/** Whether a brand writes a block of this kind. */
export function brandWritesFurniture(brand: PackageBrandWrite, kind: HeaderFooterKind): boolean {
  if (kind === 'header')
    return brand.logo !== null || paragraphSpecs('header', brand.header, null, null, 1).length > 0;
  return paragraphSpecs('footer', brand.footer, null, null, 1).length > 0;
}

/** The brand content control of one header or footer, parsed for `part`; null when empty. */
function brandBlock(
  part: OoxmlPart,
  brand: PackageBrandWrite,
  kind: HeaderFooterKind,
  logo: PlacedLogo | null,
  widthTwips: number
): OoxmlElement | null {
  const furniture = kind === 'header' ? brand.header : brand.footer;
  const colorHex = furniture?.colorHex ?? brand.colors.text;
  const specs = paragraphSpecs(kind, furniture, logo, colorHex, widthTwips);
  if (specs.length === 0) return null;
  const rule = furniture?.colorHex ?? brand.colors.primary;
  const lock = brand.locked ? '<w:lock w:val="sdtContentLocked"/>' : '';
  const root = kind === 'header' ? 'hdr' : 'ftr';
  const xml =
    `<w:${root} xmlns:w="${W}" xmlns:r="${RELATIONSHIPS_NAMESPACE_URI}" xmlns:wp="${WP_NAMESPACE_URI}"` +
    ` xmlns:a="${DRAWINGML_MAIN_NAMESPACE_URI}" xmlns:pic="${PIC_NAMESPACE_URI}">` +
    `<w:sdt><w:sdtPr><w:alias w:val="${escapeXmlAttribute(brand.name)}"/>` +
    `<w:tag w:val="${BRAND_TAG_PREFIX}${escapeXmlAttribute(brand.id)}"/>${lock}</w:sdtPr>` +
    `<w:sdtContent>${specs.map((spec) => paragraphXml(spec, rule)).join('')}</w:sdtContent></w:sdt>` +
    `</w:${root}>`;
  return parsedFragment(part, xml, (parsed) => childNamed(parsed, W, 'sdt'));
}

/** One header or footer the brand writes into. */
export interface BrandFurnitureTarget {
  readonly partName: string;
  readonly kind: HeaderFooterKind;
  readonly widthTwips: number;
  /** Where the old brand block was, or null for the default place. */
  readonly index: number | null;
  /** The brand created the part, so the block is its only content. */
  readonly created: boolean;
}

/**
 * Writes the brand block into one header or footer. A header with a logo gets a relationship
 * to `mediaPartName`. Pure; null when it cannot.
 */
export function withBrandBlock(
  pkg: OoxmlPackage,
  brand: PackageBrandWrite,
  target: BrandFurnitureTarget,
  mediaPartName: string | null
): OoxmlPackage | null {
  let next = pkg;
  let placed: PlacedLogo | null = null;
  if (target.kind === 'header' && brand.logo && mediaPartName) {
    next = withRelationshipsPartFor(next, target.partName);
    const related = withRelationship(
      next,
      target.partName,
      IMAGE_RELATIONSHIP_TYPE,
      mediaPartName.slice('/word/'.length)
    );
    if (!related.ok) return null;
    next = related.pkg;
    const docPr = allocateDrawingPropertyId(next);
    if (!docPr.ok) return null;
    placed = { logo: brand.logo, relationshipId: related.relationshipId, docPrId: docPr.id };
  }
  const part = next.parts.get(target.partName);
  if (!part) return null;
  const block = brandBlock(part, brand, target.kind, placed, target.widthTwips);
  if (!block) return next;
  let edited;
  if (target.created) {
    edited = replaceChildren(part, part.root.id, [block]);
  } else {
    const count = part.root.children.length;
    const index = Math.min(target.index ?? (target.kind === 'header' ? 0 : count), count);
    edited = insertChildren(part, part.root.id, index, [block]);
  }
  if (!edited.ok) return null;
  return withPart(next, edited.part);
}

/** Adds an empty paragraph to a header or footer that has no block left. */
export function withEmptyParagraphIfBare(pkg: OoxmlPackage, partName: string): OoxmlPackage | null {
  const part = pkg.parts.get(partName);
  if (!part) return null;
  if (elementChildren(part.root).length > 0) return pkg;
  const root = part.root.localName;
  const paragraph = parsedFragment(part, `<w:${root} xmlns:w="${W}"><w:p/></w:${root}>`, (parsed) =>
    childNamed(parsed, W, 'p')
  );
  if (!paragraph) return null;
  const edited = insertChildren(part, part.root.id, 0, [paragraph]);
  return edited.ok ? withPart(pkg, edited.part) : null;
}
