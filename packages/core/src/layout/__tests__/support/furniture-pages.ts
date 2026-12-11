// Shared harness for the header/footer conformance tests: package bytes → laid-out pages.
//
// It resolves each section's parts with `resolveHeaderFooterPartsBySection`, lays each story
// out once at that section's own text width (as the document furniture source does), and runs
// `layoutSemanticDocument` with the per-section furniture.

import { readFileSync } from 'node:fs';
import { readOoxmlPackage, type OoxmlPackage } from '../../../store/package/ooxml-package.ts';
import type { OoxmlPart } from '../../../store/package/ooxml-tree.ts';
import {
  resolveHeaderFooterPartsBySection,
  type HeaderFooterVariant,
} from '../../../store/package/hf-references.ts';
import {
  createFixedMeasurer,
  enumerateDocumentSections,
  geometryOfSection,
  layoutHeaderFooterStory,
  layoutSemanticDocument,
  type PageFurniture,
  type SemanticLayout,
} from '../../index.ts';

export const measurer = createFixedMeasurer(6, 14);

export type Page = SemanticLayout['pages'][number];
export type StoryRecord = NonNullable<Page['header']>;

export function loadPackage(bytes: Uint8Array): OoxmlPackage {
  const result = readOoxmlPackage(bytes);
  if (!result.ok) throw new Error(`package read failed: ${result.reason}`);
  return result.package;
}

export const fixtureBytes = (name: string): Uint8Array =>
  new Uint8Array(readFileSync(new URL(`../fixtures/${name}`, import.meta.url)));

export const fixture = (name: string): OoxmlPackage => loadPackage(fixtureBytes(name));

export function mainPart(pkg: OoxmlPackage): OoxmlPart {
  const main = pkg.parts.get(pkg.mainDocumentPart);
  if (!main) throw new Error('no main document part');
  return main;
}

/** Each section's furniture, every story laid out at that section's text width. */
export function sectionFurniture(pkg: OoxmlPackage): PageFurniture[] {
  const sections = enumerateDocumentSections(mainPart(pkg));
  return resolveHeaderFooterPartsBySection(pkg).map((section, index) => {
    const properties = sections[index]?.properties;
    const geometry = properties ? geometryOfSection(properties) : undefined;
    const width = geometry ? geometry.width - geometry.margin.left - geometry.margin.right : 468;
    const stories = (parts: ReadonlyMap<HeaderFooterVariant, OoxmlPart>) =>
      new Map(
        [...parts].map(
          ([variant, part]) =>
            [variant, layoutHeaderFooterStory(part, width, measurer, 'conformance')] as const
        )
      );
    return {
      titlePage: section.titlePage,
      evenAndOddHeaders: section.evenAndOddHeaders,
      headers: stories(section.headers),
      footers: stories(section.footers),
    };
  });
}

export function layoutPages(pkg: OoxmlPackage): readonly Page[] {
  return layoutSemanticDocument(mainPart(pkg), 1, {
    measurer,
    sectionFurniture: sectionFurniture(pkg),
  }).pages;
}

/** The text of a header or footer record, spans joined in paint order. */
export function storyText(story: StoryRecord | undefined): string | null {
  if (!story) return null;
  return story.fragments
    .flatMap((fragment) =>
      fragment.kind === 'paragraph'
        ? (fragment.lines ?? []).flatMap((line) => line.spans.map((span) => span.text))
        : []
    )
    .join('');
}

/** Collapse consecutive equal values: the order of the runs is what a section sequence shows. */
export function runs<T>(values: readonly T[]): T[] {
  return values.filter((value, index) => index === 0 || value !== values[index - 1]);
}
