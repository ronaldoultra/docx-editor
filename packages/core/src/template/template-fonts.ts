// The fonts a template names, so a developer can ship their faces with the template
// (`report-pdf-generation`, requirement on template fonts).
//
// A template names a font in a `w:rFonts` attribute of a story, the styles, or the numbering
// definitions: either directly (`w:ascii="Calibri"`) or through a theme slot
// (`w:asciiTheme="minorHAnsi"`), which the theme part resolves. A font that no part names is
// not listed, even when Word would fall back to it.
//
// The namings of each part root and each unit of the tree (table, row, cell, content control,
// paragraph) are kept for each object (`report-designer-priorities` design D1). The store keeps
// the parts and units that an edit did not change by identity, so a body edit walks again only
// the units on the path to the edited text, and reads the header, footer, styles, and
// numbering parts from the cache.

import { listedFontFamilyName } from '../store/package/font-family-name.ts';
import type { OoxmlPackage } from '../store/package/ooxml-package.ts';
import { WML_NAMESPACE_URI } from '../store/package/ooxml-shared.ts';
import type { OoxmlNode, OoxmlPart } from '../store/package/ooxml-tree.ts';
import { resolveRelationship } from '../store/package/relationships.ts';
import { templateStoryParts } from './template-markers.ts';

const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const DRAWINGML_NAMESPACE_URI = 'http://schemas.openxmlformats.org/drawingml/2006/main';

/** The most distinct font names listed. A hostile file cannot grow the list past this. */
export const MAX_TEMPLATE_FONTS = 256;

/** The deepest element nesting the walks follow. */
const MAX_WALK_DEPTH = 256;

const DIRECT_ATTRIBUTES = ['ascii', 'hAnsi', 'eastAsia', 'cs'] as const;
const THEME_ATTRIBUTES = ['asciiTheme', 'hAnsiTheme', 'eastAsiaTheme', 'cstheme'] as const;

/** Theme slot names (`minorHAnsi`) to theme font scheme entries (`minor` + `latin`). */
const THEME_SLOTS: Readonly<Record<string, readonly ['major' | 'minor', 'latin' | 'ea' | 'cs']>> = {
  majorAscii: ['major', 'latin'],
  majorHAnsi: ['major', 'latin'],
  majorEastAsia: ['major', 'ea'],
  majorBidi: ['major', 'cs'],
  minorAscii: ['minor', 'latin'],
  minorHAnsi: ['minor', 'latin'],
  minorEastAsia: ['minor', 'ea'],
  minorBidi: ['minor', 'cs'],
};

function attribute(node: OoxmlNode, namespaceUri: string, localName: string): string | undefined {
  if (node.kind === 'textValue') return undefined;
  for (const entry of node.attributes) {
    if (entry.localName === localName && entry.namespaceUri === namespaceUri) return entry.value;
  }
  return undefined;
}

function childNamed(node: OoxmlNode | undefined, namespaceUri: string, localName: string) {
  if (!node || node.kind === 'textValue') return undefined;
  return node.children.find(
    (child) =>
      child.kind !== 'textValue' &&
      child.namespaceUri === namespaceUri &&
      child.localName === localName
  );
}

/** A part the main document relates with this type, if the package holds its tree. */
function relatedPart(pkg: OoxmlPackage, type: string): OoxmlPart | undefined {
  for (const record of pkg.relationships.get(pkg.mainDocumentPart) ?? []) {
    if (record.type !== `${REL}/${type}`) continue;
    const resolved = resolveRelationship(record);
    if (resolved.mode !== 'Internal' || !resolved.target.ok) continue;
    const part = pkg.parts.get(resolved.target.partName);
    if (part) return part;
  }
  return undefined;
}

/** The theme typeface of one slot, such as `minor` + `latin`, or null. */
function themeTypeface(
  theme: OoxmlPart | undefined,
  scheme: 'major' | 'minor',
  script: 'latin' | 'ea' | 'cs'
): string | null {
  if (!theme) return null;
  const elements = childNamed(theme.root, DRAWINGML_NAMESPACE_URI, 'themeElements');
  const fontScheme = childNamed(elements, DRAWINGML_NAMESPACE_URI, 'fontScheme');
  const font = childNamed(fontScheme, DRAWINGML_NAMESPACE_URI, `${scheme}Font`);
  const entry = childNamed(font, DRAWINGML_NAMESPACE_URI, script);
  return entry ? listedFontFamilyName(attribute(entry, '', 'typeface')) : null;
}

/** One font naming of a part: a family name, or a theme slot that the theme part resolves. */
type FontNaming =
  | { readonly kind: 'direct'; readonly name: string }
  | {
      readonly kind: 'theme';
      readonly scheme: 'major' | 'minor';
      readonly script: 'latin' | 'ea' | 'cs';
    };

/** The distinct font namings of each unit object, at the depth it was walked from. */
const nodeNamings = new WeakMap<
  OoxmlNode,
  { readonly depth: number; readonly namings: readonly FontNaming[] }
>();

/**
 * The nodes whose namings are cached. An edit replaces only the units on the path to the
 * edited text, so their unchanged siblings come from the cache.
 */
const UNIT_KINDS: ReadonlySet<OoxmlNode['kind']> = new Set([
  'table',
  'tableRow',
  'tableCell',
  'contentControl',
  'paragraph',
]);

const NO_NAMINGS: readonly FontNaming[] = Object.freeze([]);

/** Counts the node walks, so tests can check that the cache skips unchanged units and parts. */
export const templateFontWalks = { nodes: 0 };

/**
 * The distinct namings of one node, in order. Direct names stop at `MAX_TEMPLATE_FONTS`: the
 * list of the whole template cannot hold more, so a later direct name can never be listed.
 */
class NamingList {
  readonly namings: FontNaming[] = [];
  private readonly seen = new Set<string>();
  private directCount = 0;

  add(naming: FontNaming): void {
    if (naming.kind === 'direct' && this.directCount >= MAX_TEMPLATE_FONTS) return;
    const key =
      naming.kind === 'direct' ? `d:${naming.name}` : `t:${naming.scheme}:${naming.script}`;
    if (this.seen.has(key)) return;
    this.seen.add(key);
    if (naming.kind === 'direct') this.directCount += 1;
    this.namings.push(naming);
  }

  addFonts(rFonts: OoxmlNode): void {
    for (const name of DIRECT_ATTRIBUTES) {
      const family = listedFontFamilyName(attribute(rFonts, WML_NAMESPACE_URI, name));
      if (family !== null) this.add({ kind: 'direct', name: family });
    }
    for (const name of THEME_ATTRIBUTES) {
      const slot = attribute(rFonts, WML_NAMESPACE_URI, name);
      const target = slot === undefined ? undefined : THEME_SLOTS[slot];
      if (target) this.add({ kind: 'theme', scheme: target[0], script: target[1] });
    }
  }
}

/** Walk `node`, at `depth` below its part root, into `list`. Units come from the cache. */
function walkInto(node: OoxmlNode, depth: number, list: NamingList): void {
  if (node.kind === 'textValue' || depth > MAX_WALK_DEPTH) return;
  if (node.namespaceUri === WML_NAMESPACE_URI && node.localName === 'rFonts') {
    list.addFonts(node);
    return;
  }
  for (const child of node.children) {
    if (child.kind !== 'textValue' && UNIT_KINDS.has(child.kind) && depth + 1 <= MAX_WALK_DEPTH) {
      for (const naming of namingsOf(child, depth + 1)) list.add(naming);
    } else {
      walkInto(child, depth + 1, list);
    }
  }
}

/** The distinct namings of one node, which sits at `depth` levels below its part root. */
function namingsOf(node: OoxmlNode, depth: number): readonly FontNaming[] {
  const cached = nodeNamings.get(node);
  if (cached?.depth === depth) return cached.namings;
  templateFontWalks.nodes += 1;
  const list = new NamingList();
  walkInto(node, depth, list);
  const namings = list.namings.length === 0 ? NO_NAMINGS : Object.freeze(list.namings);
  nodeNamings.set(node, { depth, namings });
  return namings;
}

/**
 * Every font the template names, in the order the parts first name them: the stories, then
 * the styles, then the numbering definitions.
 */
export function templateFonts(pkg: OoxmlPackage): readonly string[] {
  const theme = relatedPart(pkg, 'theme');
  const fonts = new Set<string>();
  // Many blocks name the same theme slot: resolve each slot one time.
  const slots = new Map<string, string | null>();
  const slotTypeface = (scheme: 'major' | 'minor', script: 'latin' | 'ea' | 'cs') => {
    const key = `${scheme}:${script}`;
    if (!slots.has(key)) slots.set(key, themeTypeface(theme, scheme, script));
    return slots.get(key) ?? null;
  };
  const add = (namings: readonly FontNaming[]): void => {
    for (const naming of namings) {
      if (fonts.size >= MAX_TEMPLATE_FONTS) return;
      const name =
        naming.kind === 'direct' ? naming.name : slotTypeface(naming.scheme, naming.script);
      if (name !== null) fonts.add(name);
    }
  };
  for (const { part } of templateStoryParts(pkg)) add(namingsOf(part.root, 0));
  for (const type of ['styles', 'numbering']) {
    const part = relatedPart(pkg, type);
    if (part) add(namingsOf(part.root, 0));
  }
  return Object.freeze([...fonts]);
}
