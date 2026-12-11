// Client brand theme: the brand colors into `a:clrScheme` and the brand fonts into
// `a:fontScheme` of `word/theme/theme1.xml`.
//
// A package without a theme part gets the full Office theme structure (`a:themeElements` with
// a format scheme, object defaults and the extra color scheme list), because Word asks to
// repair a theme part that lacks one of them. A package with a theme keeps everything but the
// color slots and the Latin typefaces the brand sets. A theme part that has no color or font
// scheme is not usable, so the brand writes a new theme in its place.
//
// Security: every value is a validated `RRGGBB` color or font name, and still goes through
// the XML attribute escape.
import type { OoxmlElement, OoxmlPart } from './ooxml-tree.ts';
import { readOoxmlPart } from './ooxml-tree.ts';
import { withPart, type OoxmlPackage } from './ooxml-package.ts';
import { DRAWINGML_MAIN_NAMESPACE_URI } from './ooxml-shared.ts';
import { replaceNode } from './ooxml-edit.ts';
import { withNewPart, withRelationship, withRelationshipsPartFor } from './package-edit.ts';
import { resolveRelationship } from './relationships.ts';
import { escapeXmlAttribute } from './sinks.ts';
import { childNamed, parsedFragment } from './brand-xml.ts';
import type { PackageBrandColors, PackageBrandFonts } from './brand-validate.ts';

const A = DRAWINGML_MAIN_NAMESPACE_URI;
const THEME_RELATIONSHIP =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/theme';
const THEME_CONTENT_TYPE = 'application/vnd.openxmlformats-officedocument.theme+xml';
const THEME_PART = '/word/theme/theme1.xml';

/** The color scheme slots in schema order, with the Office theme values. */
const OFFICE_COLORS: ReadonlyArray<readonly [slot: string, xml: string]> = [
  ['dk1', '<a:sysClr val="windowText" lastClr="000000"/>'],
  ['lt1', '<a:sysClr val="window" lastClr="FFFFFF"/>'],
  ['dk2', '<a:srgbClr val="44546A"/>'],
  ['lt2', '<a:srgbClr val="E7E6E6"/>'],
  ['accent1', '<a:srgbClr val="4472C4"/>'],
  ['accent2', '<a:srgbClr val="ED7D31"/>'],
  ['accent3', '<a:srgbClr val="A5A5A5"/>'],
  ['accent4', '<a:srgbClr val="FFC000"/>'],
  ['accent5', '<a:srgbClr val="5B9BD5"/>'],
  ['accent6', '<a:srgbClr val="70AD47"/>'],
  ['hlink', '<a:srgbClr val="0563C1"/>'],
  ['folHlink', '<a:srgbClr val="954F72"/>'],
];

const ACCENT_SLOTS = ['accent3', 'accent4', 'accent5', 'accent6'] as const;

/** The Office 2013 format scheme, unchanged by a brand. */
const PH = (mods: string) => `<a:schemeClr val="phClr">${mods}</a:schemeClr>`;
const GS = (pos: number, mods: string) => `<a:gs pos="${pos}">${PH(mods)}</a:gs>`;
const LIN = '<a:lin ang="5400000" scaled="0"/>';
const LINE = (width: number) =>
  `<a:ln w="${width}" cap="flat" cmpd="sng" algn="ctr"><a:solidFill>${PH('')}</a:solidFill>` +
  '<a:prstDash val="solid"/><a:miter lim="800000"/></a:ln>';
const FORMAT_SCHEME =
  '<a:fmtScheme name="Office"><a:fillStyleLst>' +
  `<a:solidFill>${PH('')}</a:solidFill>` +
  '<a:gradFill rotWithShape="1"><a:gsLst>' +
  GS(0, '<a:lumMod val="110000"/><a:satMod val="105000"/><a:tint val="67000"/>') +
  GS(50000, '<a:lumMod val="105000"/><a:satMod val="103000"/><a:tint val="73000"/>') +
  GS(100000, '<a:lumMod val="105000"/><a:satMod val="109000"/><a:tint val="81000"/>') +
  `</a:gsLst>${LIN}</a:gradFill>` +
  '<a:gradFill rotWithShape="1"><a:gsLst>' +
  GS(0, '<a:satMod val="103000"/><a:lumMod val="102000"/><a:tint val="94000"/>') +
  GS(50000, '<a:satMod val="110000"/><a:lumMod val="100000"/><a:shade val="100000"/>') +
  GS(100000, '<a:lumMod val="99000"/><a:satMod val="120000"/><a:shade val="78000"/>') +
  `</a:gsLst>${LIN}</a:gradFill>` +
  `</a:fillStyleLst><a:lnStyleLst>${LINE(6350)}${LINE(12700)}${LINE(19050)}</a:lnStyleLst>` +
  '<a:effectStyleLst><a:effectStyle><a:effectLst/></a:effectStyle>' +
  '<a:effectStyle><a:effectLst/></a:effectStyle><a:effectStyle><a:effectLst>' +
  '<a:outerShdw blurRad="57150" dist="19050" dir="5400000" algn="ctr" rotWithShape="0">' +
  '<a:srgbClr val="000000"><a:alpha val="63000"/></a:srgbClr></a:outerShdw>' +
  '</a:effectLst></a:effectStyle></a:effectStyleLst><a:bgFillStyleLst>' +
  `<a:solidFill>${PH('')}</a:solidFill>` +
  `<a:solidFill>${PH('<a:tint val="95000"/><a:satMod val="170000"/>')}</a:solidFill>` +
  '<a:gradFill rotWithShape="1"><a:gsLst>' +
  GS(
    0,
    '<a:tint val="93000"/><a:satMod val="150000"/><a:shade val="98000"/><a:lumMod val="102000"/>'
  ) +
  GS(
    50000,
    '<a:tint val="98000"/><a:satMod val="130000"/><a:shade val="90000"/><a:lumMod val="103000"/>'
  ) +
  GS(100000, '<a:shade val="63000"/><a:satMod val="120000"/>') +
  `</a:gsLst>${LIN}</a:gradFill></a:bgFillStyleLst></a:fmtScheme>`;

/** The brand value of each color slot it sets. */
function brandSlots(colors: PackageBrandColors): ReadonlyMap<string, string> {
  const slots = new Map<string, string>([['accent1', colors.primary]]);
  if (colors.secondary) slots.set('accent2', colors.secondary);
  colors.accents.forEach((color, index) => {
    const slot = ACCENT_SLOTS[index];
    if (slot) slots.set(slot, color);
  });
  if (colors.text) slots.set('dk1', colors.text);
  if (colors.hyperlink) slots.set('hlink', colors.hyperlink);
  return slots;
}

const srgb = (hex: string) => `<a:srgbClr val="${escapeXmlAttribute(hex)}"/>`;
const latin = (typeface: string) => `<a:latin typeface="${escapeXmlAttribute(typeface)}"/>`;
const scriptFonts = (typeface: string) =>
  `${latin(typeface)}<a:ea typeface=""/><a:cs typeface=""/>`;

/** A full Office theme with the brand colors and fonts. */
function themeXml(colors: PackageBrandColors, fonts: PackageBrandFonts): string {
  const slots = brandSlots(colors);
  const scheme = OFFICE_COLORS.map(([slot, office]) => {
    const brand = slots.get(slot);
    return `<a:${slot}>${brand ? srgb(brand) : office}</a:${slot}>`;
  }).join('');
  return (
    `<a:theme xmlns:a="${A}" name="Office Theme"><a:themeElements>` +
    `<a:clrScheme name="Office">${scheme}</a:clrScheme>` +
    '<a:fontScheme name="Office">' +
    `<a:majorFont>${scriptFonts(fonts.headings)}</a:majorFont>` +
    `<a:minorFont>${scriptFonts(fonts.body)}</a:minorFont>` +
    `</a:fontScheme>${FORMAT_SCHEME}</a:themeElements>` +
    '<a:objectDefaults/><a:extraClrSchemeLst/></a:theme>'
  );
}

/** The theme part the main document relates, or the conventional part name with no relation. */
function relatedThemePart(pkg: OoxmlPackage): OoxmlPart | null {
  const record = (pkg.relationships.get(pkg.mainDocumentPart) ?? []).find(
    (candidate) => candidate.type === THEME_RELATIONSHIP
  );
  if (!record) return null;
  const resolved = resolveRelationship(record);
  if (resolved.mode !== 'Internal' || !resolved.target.ok) return null;
  return pkg.parts.get(resolved.target.partName) ?? null;
}

/** Adds the theme part, its content type, and the relationship from the main document. */
function withNewTheme(pkg: OoxmlPackage, xml: string): OoxmlPackage | null {
  const read = readOoxmlPart(xml, { name: THEME_PART, contentType: THEME_CONTENT_TYPE });
  if (!read.ok) return null;
  let next = pkg;
  if (pkg.parts.has(THEME_PART) || pkg.partBytes.has(THEME_PART)) {
    // An unrelated part holds the conventional name: give it the new tree and relate it.
    const existing = pkg.parts.get(THEME_PART);
    if (!existing) return null;
    next = withPart(next, { ...existing, root: read.part.root });
  } else {
    next = withNewPart(next, THEME_PART, read.part.root, THEME_CONTENT_TYPE);
    if (!next.parts.has(THEME_PART)) return null;
  }
  next = withRelationshipsPartFor(next, next.mainDocumentPart);
  const related = withRelationship(
    next,
    next.mainDocumentPart,
    THEME_RELATIONSHIP,
    'theme/theme1.xml'
  );
  return related.ok ? related.pkg : null;
}

function schemesOf(
  root: OoxmlElement
): { readonly colors: OoxmlElement; readonly fonts: OoxmlElement } | null {
  const elements = childNamed(root, A, 'themeElements');
  const colors = elements ? childNamed(elements, A, 'clrScheme') : null;
  const fonts = elements ? childNamed(elements, A, 'fontScheme') : null;
  return colors && fonts ? { colors, fonts } : null;
}

/** Replaces one element of the theme with engine markup; null when it cannot. */
function replacedWith(part: OoxmlPart, target: OoxmlElement, xml: string): OoxmlPart | null {
  const fragment = parsedFragment(part, `<a:theme xmlns:a="${A}">${xml}</a:theme>`, (root) =>
    childNamed(root, A, target.localName)
  );
  if (!fragment) return null;
  const replaced = replaceNode(part, target.id, fragment);
  return replaced.ok ? replaced.part : null;
}

/** Writes the brand slots and typefaces into an existing theme; null when it lacks one. */
function updatedTheme(
  part: OoxmlPart,
  colors: PackageBrandColors,
  fonts: PackageBrandFonts
): OoxmlPart | null {
  let current: OoxmlPart = part;
  const schemes = schemesOf(current.root);
  if (!schemes) return null;
  for (const [slot, hex] of brandSlots(colors)) {
    const target = childNamed(schemesOf(current.root)!.colors, A, slot);
    if (!target) return null;
    const next = replacedWith(current, target, `<a:${slot}>${srgb(hex)}</a:${slot}>`);
    if (!next) return null;
    current = next;
  }
  for (const [scheme, typeface] of [
    ['majorFont', fonts.headings],
    ['minorFont', fonts.body],
  ] as const) {
    const font = childNamed(schemesOf(current.root)!.fonts, A, scheme);
    const target = font ? childNamed(font, A, 'latin') : null;
    if (!target) return null;
    const next = replacedWith(current, target, latin(typeface));
    if (!next) return null;
    current = next;
  }
  return current;
}

/**
 * Writes the brand colors and fonts into the theme, and creates the theme part when the
 * package has none. Pure; null when the package cannot take the theme.
 */
export function withBrandTheme(
  pkg: OoxmlPackage,
  colors: PackageBrandColors,
  fonts: PackageBrandFonts
): OoxmlPackage | null {
  const existing = relatedThemePart(pkg);
  if (!existing) return withNewTheme(pkg, themeXml(colors, fonts));
  const updated = updatedTheme(existing, colors, fonts);
  if (updated) return withPart(pkg, updated);
  // A theme without a color or font scheme: write a full theme in the same part.
  const read = readOoxmlPart(themeXml(colors, fonts), {
    name: existing.name,
    contentType: existing.contentType,
  });
  return read.ok ? withPart(pkg, { ...existing, root: read.part.root }) : null;
}
