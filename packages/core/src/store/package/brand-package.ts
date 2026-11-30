// Client brand package write: apply, replace and remove a brand as one pure package transform.
//
// `applyPackageBrand` writes the theme, the styles, and the brand block of the `default`
// header and footer of each section, creating a missing header or footer. Before it writes,
// it removes every brand block from every header and footer part, so brand B replaces
// brand A wherever A was, and a null brand removes the blocks and keeps the theme and styles.
// The write is all-or-nothing: any step that fails returns a rejection and no package.
import type { OoxmlPackage } from './ooxml-package.ts';
import type { HeaderFooterLifecycleResult } from './hf-lifecycle.ts';
import {
  collectSectionPropertyNodes,
  resolveHeaderFooterResolutionBySection,
  type HeaderFooterKind,
} from './hf-references.ts';
import { withBrandTheme } from './brand-theme.ts';
import { withBrandStyles } from './brand-styles.ts';
import {
  BRAND_TAG_PREFIX,
  brandTagOf,
  brandWritesFurniture,
  contentWidthTwips,
  isFurniturePart,
  withBrandBlock,
  withBrandMedia,
  withEmptyParagraphIfBare,
  withoutBrandBlocks,
  withoutUnusedBrandMedia,
  type BrandFurnitureTarget,
} from './brand-furniture.ts';
import type { PackageBrandWrite } from './brand-validate.ts';

/** Cap on header and footer parts a brand write visits; a document has a handful. */
const MAX_FURNITURE_PARTS = 512;
const KINDS: readonly HeaderFooterKind[] = ['header', 'footer'];

/** Adds an empty `default` header or footer to one section; null when it cannot. */
export type CreateSectionFurniture = (
  pkg: OoxmlPackage,
  sectionIndex: number,
  kind: HeaderFooterKind
) => { readonly pkg: OoxmlPackage; readonly partName: string } | null;

const fail = (detail: string): HeaderFooterLifecycleResult => ({
  ok: false,
  reason: 'tree-invariant',
  detail,
});

function furniturePartNames(pkg: OoxmlPackage): string[] {
  const names: string[] = [];
  for (const part of pkg.parts.values()) if (isFurniturePart(part)) names.push(part.name);
  return names;
}

/** Creates the missing `default` header or footer of each section. */
function withDefaultSlots(
  pkg: OoxmlPackage,
  kind: HeaderFooterKind,
  create: CreateSectionFurniture,
  created: Set<string>
): OoxmlPackage | null {
  let next = pkg;
  const count = resolveHeaderFooterResolutionBySection(next).length;
  for (let index = 0; index < count; index += 1) {
    const section = resolveHeaderFooterResolutionBySection(next)[index];
    if (!section) return null;
    const slots = kind === 'header' ? section.headers : section.footers;
    if (slots.has('default')) continue;
    const made = create(next, index, kind);
    if (!made) return null;
    next = made.pkg;
    created.add(made.partName);
  }
  return next;
}

/** Each distinct `default` header or footer, with the first section that shows it. */
function furnitureTargets(
  pkg: OoxmlPackage,
  kind: HeaderFooterKind,
  positions: ReadonlyMap<string, number | null>,
  created: ReadonlySet<string>
): BrandFurnitureTarget[] {
  const main = pkg.parts.get(pkg.mainDocumentPart);
  const sections = main ? collectSectionPropertyNodes(main.root) : [];
  const targets: BrandFurnitureTarget[] = [];
  const seen = new Set<string>();
  resolveHeaderFooterResolutionBySection(pkg).forEach((section, index) => {
    const slot = (kind === 'header' ? section.headers : section.footers).get('default');
    if (!slot || seen.has(slot.partName)) return;
    seen.add(slot.partName);
    targets.push({
      partName: slot.partName,
      kind,
      widthTwips: contentWidthTwips(sections[index] ?? null),
      index: positions.get(slot.partName) ?? null,
      created: created.has(slot.partName),
    });
  });
  return targets;
}

/**
 * Applies a brand to a package, replaces an earlier brand, or removes the brand blocks with
 * `null`. One pure transform for one undo step.
 */
export function applyPackageBrand(
  pkg: OoxmlPackage,
  brand: PackageBrandWrite | null,
  create: CreateSectionFurniture
): HeaderFooterLifecycleResult {
  let next: OoxmlPackage | null = pkg;
  if (brand) {
    next = withBrandTheme(next, brand.colors, brand.fonts);
    if (!next) return fail('brand-theme');
    next = withBrandStyles(next, brand);
    if (!next) return fail('brand-styles');
  }

  const names = furniturePartNames(next);
  if (names.length > MAX_FURNITURE_PARTS) return fail('furniture-count');
  const positions = new Map<string, number | null>();
  const media: string[] = [];
  for (const name of names) {
    const removal = withoutBrandBlocks(next, name);
    if (!removal) return fail('brand-removal');
    next = removal.pkg;
    positions.set(name, removal.index);
    for (const part of removal.media) media.push(part);
  }

  if (brand) {
    const created = new Set<string>();
    for (const kind of KINDS) {
      if (!brandWritesFurniture(brand, kind)) continue;
      next = withDefaultSlots(next, kind, create, created);
      if (!next) return fail('furniture-creation');
    }
    let mediaPartName: string | null = null;
    if (brand.logo) {
      const added = withBrandMedia(next, brand.logo);
      next = added.pkg;
      mediaPartName = added.partName;
    }
    for (const kind of KINDS) {
      if (!brandWritesFurniture(brand, kind)) continue;
      for (const target of furnitureTargets(next, kind, positions, created)) {
        next = withBrandBlock(next, brand, target, mediaPartName);
        if (!next) return fail('brand-block');
      }
    }
    if (mediaPartName) media.push(mediaPartName);
  }

  for (const name of furniturePartNames(next)) {
    next = withEmptyParagraphIfBare(next, name);
    if (!next) return fail('furniture-paragraph');
  }
  return { ok: true, package: withoutUnusedBrandMedia(next, media), impact: 'global' };
}

/**
 * The id of the brand a package carries: the tag of the first brand block in a `default`
 * header or footer, then in any header or footer part. Null when it has none.
 */
export function readPackageBrandId(pkg: OoxmlPackage): string | null {
  const ordered: string[] = [];
  for (const section of resolveHeaderFooterResolutionBySection(pkg)) {
    const header = section.headers.get('default');
    const footer = section.footers.get('default');
    if (header) ordered.push(header.partName);
    if (footer) ordered.push(footer.partName);
  }
  const names = ordered.concat(furniturePartNames(pkg)).slice(0, MAX_FURNITURE_PARTS * 2);
  for (const name of names) {
    const part = pkg.parts.get(name);
    if (!part) continue;
    for (const child of part.root.children) {
      const tag = brandTagOf(child);
      if (tag) return tag.slice(BRAND_TAG_PREFIX.length);
    }
  }
  return null;
}
