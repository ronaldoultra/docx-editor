// Client brand styles: the body font into `w:docDefaults`, the heading font and primary color
// into `Title` and `Heading1` to `Heading3`, and the hyperlink color into `Hyperlink`.
//
// Each value is written twice (design D2): as a literal (`w:ascii`, `w:val`) for a reader
// without the theme part, and as a theme reference (`w:asciiTheme`, `w:themeColor`) that Word
// prefers. The two agree, because the brand writes the same values into the theme.
//
// An existing style keeps everything but its `w:rFonts` and `w:color`; a missing style is
// created with Word's built-in shape. A missing styles part is created and related.
//
// Security: every value is a validated color or font name, and still goes through the XML
// attribute escape.
import type { OoxmlElement, OoxmlPart } from './ooxml-tree.ts';
import { readOoxmlPart } from './ooxml-tree.ts';
import { withPart, type OoxmlPackage } from './ooxml-package.ts';
import { WML_NAMESPACE_URI } from './ooxml-shared.ts';
import { insertChildren, replaceNode, findNode } from './ooxml-edit.ts';
import { stylesPartOf } from './ooxml-indexes.ts';
import { withNewPart, withRelationship, withRelationshipsPartFor } from './package-edit.ts';
import { escapeXmlAttribute } from './sinks.ts';
import {
  attributeValue,
  childNamed,
  elementChildren,
  parsedFragment,
  sequenceIndex,
} from './brand-xml.ts';
import { defaultStyleIdOf } from './style-definition-edit.ts';
import type { PackageBrandWrite } from './brand-validate.ts';

const W = WML_NAMESPACE_URI;
const STYLES_PART = '/word/styles.xml';
const STYLES_CONTENT_TYPE =
  'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml';
const STYLES_RELATIONSHIP =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles';

const STYLES_ORDER = ['docDefaults', 'latentStyles', 'style'];
const DOC_DEFAULTS_ORDER = ['rPrDefault', 'pPrDefault'];
const STYLE_ORDER = [
  'name',
  'aliases',
  'basedOn',
  'next',
  'link',
  'autoRedefine',
  'hidden',
  'uiPriority',
  'semiHidden',
  'unhideWhenUsed',
  'qFormat',
  'locked',
  'personal',
  'personalCompose',
  'personalReply',
  'rsid',
  'pPr',
  'rPr',
  'tblPr',
  'trPr',
  'tcPr',
  'tblStylePr',
];
const RPR_ORDER = [
  'rStyle',
  'rFonts',
  'b',
  'bCs',
  'i',
  'iCs',
  'caps',
  'smallCaps',
  'strike',
  'dstrike',
  'outline',
  'shadow',
  'emboss',
  'imprint',
  'noProof',
  'snapToGrid',
  'vanish',
  'webHidden',
  'color',
  'spacing',
  'w',
  'kern',
  'position',
  'sz',
  'szCs',
  'highlight',
  'u',
  'effect',
  'bdr',
  'shd',
  'fitText',
  'vertAlign',
  'rtl',
  'cs',
  'em',
  'lang',
  'eastAsianLayout',
  'specVanish',
  'oMath',
];

const wrap = (inner: string) => `<w:styles xmlns:w="${W}">${inner}</w:styles>`;
const attr = (value: string) => escapeXmlAttribute(value);

function fontsXml(name: string, theme: 'minorHAnsi' | 'majorHAnsi'): string {
  const n = attr(name);
  return (
    `<w:rFonts w:ascii="${n}" w:hAnsi="${n}" w:eastAsia="${n}" w:cs="${n}" ` +
    `w:asciiTheme="${theme}" w:hAnsiTheme="${theme}"/>`
  );
}

const colorXml = (hex: string, theme: string) =>
  `<w:color w:val="${attr(hex)}" w:themeColor="${theme}"/>`;

/** One brand style: its id, the run properties it gets, and its markup when it is missing. */
interface BrandStyle {
  readonly styleId: string;
  readonly runProperties: string;
  readonly created: (basedOn: string | null) => string;
}

const HEADINGS: ReadonlyArray<readonly [level: number, before: number, halfPoints: number]> = [
  [1, 240, 32],
  [2, 40, 26],
  [3, 40, 24],
];

function brandStyles(brand: PackageBrandWrite, characterDefault: string | null): BrandStyle[] {
  const headingRun =
    fontsXml(brand.fonts.headings, 'majorHAnsi') + colorXml(brand.colors.primary, 'accent1');
  const based = (id: string | null) => (id ? `<w:basedOn w:val="${attr(id)}"/>` : '');
  const styles: BrandStyle[] = [
    {
      styleId: 'Title',
      runProperties: headingRun,
      created: (basedOn) =>
        '<w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/>' +
        `${based(basedOn)}${basedOn ? `<w:next w:val="${attr(basedOn)}"/>` : ''}` +
        '<w:uiPriority w:val="10"/><w:qFormat/>' +
        '<w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/><w:contextualSpacing/></w:pPr>' +
        `<w:rPr>${headingRun}<w:kern w:val="28"/><w:sz w:val="56"/><w:szCs w:val="56"/></w:rPr></w:style>`,
    },
  ];
  for (const [level, before, halfPoints] of HEADINGS) {
    styles.push({
      styleId: `Heading${level}`,
      runProperties: headingRun,
      created: (basedOn) =>
        `<w:style w:type="paragraph" w:styleId="Heading${level}"><w:name w:val="heading ${level}"/>` +
        `${based(basedOn)}${basedOn ? `<w:next w:val="${attr(basedOn)}"/>` : ''}` +
        '<w:uiPriority w:val="9"/><w:qFormat/>' +
        `<w:pPr><w:keepNext/><w:keepLines/><w:spacing w:before="${before}" w:after="0"/>` +
        `<w:outlineLvl w:val="${level - 1}"/></w:pPr>` +
        `<w:rPr>${headingRun}<w:sz w:val="${halfPoints}"/><w:szCs w:val="${halfPoints}"/></w:rPr></w:style>`,
    });
  }
  const hyperlink = brand.colors.hyperlink;
  if (hyperlink) {
    const run = colorXml(hyperlink, 'hyperlink');
    styles.push({
      styleId: 'Hyperlink',
      runProperties: run,
      created: () =>
        '<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/>' +
        `${based(characterDefault)}<w:uiPriority w:val="99"/><w:unhideWhenUsed/>` +
        `<w:rPr>${run}<w:u w:val="single"/></w:rPr></w:style>`,
    });
  }
  return styles;
}

/** The styles part, created and related when the package has none. */
function stylesPartForWrite(
  pkg: OoxmlPackage
): { readonly pkg: OoxmlPackage; readonly part: OoxmlPart } | null {
  const existing = stylesPartOf(pkg);
  if (existing) return { pkg, part: existing };
  const read = readOoxmlPart(wrap(''), { name: STYLES_PART, contentType: STYLES_CONTENT_TYPE });
  if (!read.ok) return null;
  let next = withNewPart(pkg, STYLES_PART, read.part.root, STYLES_CONTENT_TYPE);
  const part = next.parts.get(STYLES_PART);
  if (!part) return null;
  next = withRelationshipsPartFor(next, next.mainDocumentPart);
  const related = withRelationship(next, next.mainDocumentPart, STYLES_RELATIONSHIP, 'styles.xml');
  return related.ok ? { pkg: related.pkg, part } : null;
}

/**
 * The child `localName` of `parent`, inserted empty in schema order when it is missing.
 * `fragment` is the styles markup that holds the new child, and `pick` finds it there.
 */
function ensuredChild(
  part: OoxmlPart,
  parent: OoxmlElement,
  localName: string,
  order: readonly string[],
  fragment: string,
  pick: (root: OoxmlElement) => OoxmlElement | null
): { readonly part: OoxmlPart; readonly child: OoxmlElement } | null {
  const existing = childNamed(parent, W, localName);
  if (existing) return { part, child: existing };
  const child = parsedFragment(part, wrap(fragment), pick);
  if (!child) return null;
  const inserted = insertChildren(
    part,
    parent.id,
    sequenceIndex(parent.children, localName, order),
    [child]
  );
  if (!inserted.ok) return null;
  const placed = findNode(inserted.part, child.id);
  return placed && placed.kind !== 'textValue' ? { part: inserted.part, child: placed } : null;
}

/** Replaces the children of `rPr` that `runProperties` names, in schema order. */
function withRunProperties(
  part: OoxmlPart,
  rPr: OoxmlElement,
  runProperties: string
): OoxmlPart | null {
  const source = parsedFragment(
    part,
    wrap(`<w:style><w:rPr>${runProperties}</w:rPr></w:style>`),
    (root) => {
      const style = childNamed(root, W, 'style');
      return style ? childNamed(style, W, 'rPr') : null;
    }
  );
  if (!source) return null;
  const added = elementChildren(source);
  const names = new Set(added.map((child) => child.localName));
  let children = rPr.children.filter(
    (child) => child.kind === 'textValue' || child.namespaceUri !== W || !names.has(child.localName)
  );
  for (const child of added) {
    const index = sequenceIndex(children, child.localName, RPR_ORDER);
    children = [...children.slice(0, index), child, ...children.slice(index)];
  }
  const replaced = replaceNode(part, rPr.id, { ...rPr, children } as OoxmlElement);
  return replaced.ok ? replaced.part : null;
}

function styleById(root: OoxmlElement, styleId: string): OoxmlElement | null {
  return (
    elementChildren(root).find(
      (child) =>
        child.namespaceUri === W &&
        child.localName === 'style' &&
        attributeValue(child, 'styleId') === styleId
    ) ?? null
  );
}

/** `w:docDefaults/w:rPrDefault/w:rPr/w:rFonts` set to the body font. */
function withDefaultFonts(part: OoxmlPart, body: string): OoxmlPart | null {
  const defaults = ensuredChild(
    part,
    part.root,
    'docDefaults',
    STYLES_ORDER,
    '<w:docDefaults/>',
    (root) => childNamed(root, W, 'docDefaults')
  );
  if (!defaults) return null;
  const runDefault = ensuredChild(
    defaults.part,
    defaults.child,
    'rPrDefault',
    DOC_DEFAULTS_ORDER,
    '<w:docDefaults><w:rPrDefault/></w:docDefaults>',
    (root) => {
      const docDefaults = childNamed(root, W, 'docDefaults');
      return docDefaults ? childNamed(docDefaults, W, 'rPrDefault') : null;
    }
  );
  if (!runDefault) return null;
  const rPr = ensuredChild(
    runDefault.part,
    runDefault.child,
    'rPr',
    ['rPr'],
    '<w:docDefaults><w:rPrDefault><w:rPr/></w:rPrDefault></w:docDefaults>',
    (root) => {
      const docDefaults = childNamed(root, W, 'docDefaults');
      const rPrDefault = docDefaults ? childNamed(docDefaults, W, 'rPrDefault') : null;
      return rPrDefault ? childNamed(rPrDefault, W, 'rPr') : null;
    }
  );
  if (!rPr) return null;
  return withRunProperties(rPr.part, rPr.child, fontsXml(body, 'minorHAnsi'));
}

/** One brand style written into an existing style, or appended when it is missing. */
function withStyle(part: OoxmlPart, style: BrandStyle): OoxmlPart | null {
  const existing = styleById(part.root, style.styleId);
  if (!existing) {
    const basedOn = defaultStyleIdOf(part.root, 'paragraph');
    const created = parsedFragment(part, wrap(style.created(basedOn)), (root) =>
      childNamed(root, W, 'style')
    );
    if (!created) return null;
    const inserted = insertChildren(part, part.root.id, part.root.children.length, [created]);
    return inserted.ok ? inserted.part : null;
  }
  const rPr = ensuredChild(
    part,
    existing,
    'rPr',
    STYLE_ORDER,
    '<w:style><w:rPr/></w:style>',
    (root) => {
      const parsed = childNamed(root, W, 'style');
      return parsed ? childNamed(parsed, W, 'rPr') : null;
    }
  );
  if (!rPr) return null;
  return withRunProperties(rPr.part, rPr.child, style.runProperties);
}

/**
 * Writes the brand fonts and colors into the default run fonts and the brand styles, and
 * creates the styles part or a style when it is missing. Pure; null when it cannot.
 */
export function withBrandStyles(pkg: OoxmlPackage, brand: PackageBrandWrite): OoxmlPackage | null {
  const target = stylesPartForWrite(pkg);
  if (!target) return null;
  let part: OoxmlPart | null = withDefaultFonts(target.part, brand.fonts.body);
  if (!part) return null;
  for (const style of brandStyles(brand, defaultStyleIdOf(part.root, 'character'))) {
    part = withStyle(part, style);
    if (!part) return null;
  }
  return withPart(target.pkg, part);
}
