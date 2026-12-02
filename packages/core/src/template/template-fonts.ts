// The fonts a template names, so a developer can ship their faces with the template
// (`report-pdf-generation`, requirement on template fonts).
//
// A template names a font in a `w:rFonts` attribute of a story, the styles, or the numbering
// definitions: either directly (`w:ascii="Calibri"`) or through a theme slot
// (`w:asciiTheme="minorHAnsi"`), which the theme part resolves. A font that no part names is
// not listed, even when Word would fall back to it.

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

/**
 * Every font the template names, in the order the parts first name them: the stories, then
 * the styles, then the numbering definitions.
 */
export function templateFonts(pkg: OoxmlPackage): readonly string[] {
  const theme = relatedPart(pkg, 'theme');
  const fonts = new Set<string>();
  const add = (name: string | null): void => {
    if (name !== null && fonts.size < MAX_TEMPLATE_FONTS) fonts.add(name);
  };

  const walk = (node: OoxmlNode, depth: number): void => {
    if (node.kind === 'textValue' || depth > MAX_WALK_DEPTH) return;
    if (node.namespaceUri === WML_NAMESPACE_URI && node.localName === 'rFonts') {
      for (const name of DIRECT_ATTRIBUTES) {
        add(listedFontFamilyName(attribute(node, WML_NAMESPACE_URI, name)));
      }
      for (const name of THEME_ATTRIBUTES) {
        const slot = attribute(node, WML_NAMESPACE_URI, name);
        const target = slot === undefined ? undefined : THEME_SLOTS[slot];
        if (target) add(themeTypeface(theme, target[0], target[1]));
      }
      return;
    }
    for (const child of node.children) walk(child, depth + 1);
  };

  const parts: OoxmlPart[] = templateStoryParts(pkg).map((story) => story.part);
  for (const type of ['styles', 'numbering']) {
    const part = relatedPart(pkg, type);
    if (part) parts.push(part);
  }
  for (const part of parts) walk(part.root, 0);
  return Object.freeze([...fonts]);
}
