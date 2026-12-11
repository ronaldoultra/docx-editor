// The marker collector: every `dx:` content control in the body, header, and footer stories.
//
// `validateTemplate` and `fillTemplate` call this one walk, so a template that validates cannot
// fill differently (design D7). The walk reports facts: each marker with its kind, path, story,
// control level, enclosing markers, and, for a list, its prototype. It reports only the
// problems that the walk itself finds: a bad tag, too many markers, and a vertical merge that
// crosses the edge of a row band. The other structural rules read these facts (task 2.7).
//
// The walk itself, with its cache for each unit of the tree, is in `template-marker-walk.ts`.
//
// The template is attacker-controlled. The walk visits each node once, stops at
// `MAX_TEMPLATE_MARKERS`, descends no deeper than the store's content control nesting bound,
// and resolves only internal header and footer relationships of the main document part.

import type {
  ContentControlKind,
  ContentControlLevel,
} from '../store/package/content-control-nodes.ts';
import type {
  OoxmlContentControlNode,
  OoxmlNode,
  OoxmlParagraphNode,
  OoxmlPart,
} from '../store/package/ooxml-tree.ts';
import type { OoxmlPackage } from '../store/package/ooxml-package.ts';
import { resolveRelationship } from '../store/package/relationships.ts';
import { MAX_TEMPLATE_MARKERS, MarkerSink, walkStoryRoot } from './template-marker-walk.ts';
import type { TemplateComparison } from './template-condition.ts';
import type { TemplateDataPath, TemplateMarkerKind } from './template-tag.ts';

export { MAX_TEMPLATE_MARKERS, templateMarkerWalks } from './template-marker-walk.ts';

const HEADER_REL_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/header';
const FOOTER_REL_TYPE =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer';

/** The story that holds a marker. */
export type TemplateStory = 'body' | 'header' | 'footer';

/** What a `dx:list` repeats. */
export interface TemplateListPrototype {
  /** `repeatingSection`: a `w15:repeatingSection`; its first item is the prototype. */
  readonly form: 'repeatingSection' | 'content';
  /** The items of a `w15:repeatingSection`, or 1 for the content form. */
  readonly itemCount: number;
  /** The prototype content: the children of the first item, or of the control content. */
  readonly nodes: readonly OoxmlNode[];
  /**
   * The rows of a row-level prototype, in order, with nested row-level controls flattened.
   * Empty for a block-level or inline list.
   */
  readonly rows: readonly OoxmlNode[];
}

/** What every marker has. */
interface TemplateMarkerBase {
  /**
   * The position of the marker in the collection. Controls follow document order. The
   * keywords of a paragraph follow the controls inside that paragraph.
   */
  readonly index: number;
  readonly path: TemplateDataPath;
  readonly story: TemplateStory;
  readonly partName: string;
  /** The `index` of the nearest enclosing marker, or null at the top. */
  readonly parent: number | null;
  /** The number of enclosing markers. */
  readonly depth: number;
  /** The number of `dx:list` markers that hold this one, plus 1 when it is a list. */
  readonly listDepth: number;
}

/** One `dx:` content control marker. */
export interface TemplateControlMarker extends TemplateMarkerBase {
  readonly form: 'control';
  readonly tag: string;
  readonly kind: TemplateMarkerKind;
  readonly node: OoxmlContentControlNode;
  readonly controlType: ContentControlKind;
  readonly level: ContentControlLevel;
  /** The prototype of a `dx:list` marker. */
  readonly prototype?: TemplateListPrototype;
  /** The comparison of a `dx:if` or `dx:unless` marker. Absent for a truthy test. */
  readonly comparison?: TemplateComparison;
}

/** One `{{ path }}` text keyword: a scalar field marker (design D9). */
export interface TemplateKeywordMarker extends TemplateMarkerBase {
  readonly form: 'keyword';
  readonly kind: 'keyword';
  /** The paragraph that holds the keyword. */
  readonly paragraph: OoxmlParagraphNode;
  /** Model offsets of the whole `{{ … }}` text in the paragraph, as text ops address it. */
  readonly start: number;
  readonly end: number;
  /** The keyword text as written. */
  readonly text: string;
}

export type TemplateMarker = TemplateControlMarker | TemplateKeywordMarker;

/** The problems the walk finds. Their codes and severities come from the spec. */
export type TemplateCollectProblemCode =
  | 'invalid-tag'
  | 'invalid-path'
  | 'invalid-comparison'
  | 'unknown-system-field'
  | 'too-many-markers'
  | 'unsupported-prototype-content'
  | 'invalid-keyword';

export interface TemplateCollectProblem {
  readonly code: TemplateCollectProblemCode;
  /** `invalid-keyword` is a warning; the other codes are errors. */
  readonly severity: 'error' | 'warning';
  readonly partName: string;
  /** The paragraph and model offsets of an `invalid-keyword` candidate. */
  readonly paragraphId?: string;
  readonly start?: number;
  readonly end?: number;
  /** The tag of the control the problem concerns. */
  readonly tag?: string;
  /** The node id of the control the problem concerns, so an editor can select it. */
  readonly nodeId?: string;
  /** The `index` of the marker the problem concerns. */
  readonly marker?: number;
  /** A short reason, such as a path failure. Not a user-facing message. */
  readonly detail?: string;
}

/**
 * A `dx:` content control whose tag cannot be read: an unknown kind (`invalid-tag`), a path
 * that does not parse (`invalid-path`), a condition whose comparison does not parse
 * (`invalid-comparison`), or a `dx:sys` tag with an unknown name (`unknown-system-field`). It
 * is no marker, so fill and validation skip it, but a designer lists it so that the person can
 * fix or remove it.
 */
export interface TemplateInvalidControl {
  readonly code: 'invalid-tag' | 'invalid-path' | 'invalid-comparison' | 'unknown-system-field';
  readonly tag: string;
  /** The marker kind that the tag names, when the kind is known (an `invalid-path`). */
  readonly kind?: TemplateMarkerKind;
  /**
   * The path part of the tag as written, after `dx:<kind>:`, or `''` when it has none. For an
   * `invalid-comparison`, the path without the comparison. For an `unknown-system-field`, the name.
   */
  readonly path: string;
  readonly node: OoxmlContentControlNode;
  readonly level: ContentControlLevel;
  readonly story: TemplateStory;
  readonly partName: string;
  /** The `index` of the nearest enclosing marker, or null at the top. */
  readonly parent: number | null;
  /** The number of markers before it in document order: it comes before that marker index. */
  readonly before: number;
}

export interface TemplateMarkerCollection {
  readonly markers: readonly TemplateMarker[];
  /** The `dx:` controls whose tag cannot be read, in document order. */
  readonly invalidControls: readonly TemplateInvalidControl[];
  readonly problems: readonly TemplateCollectProblem[];
  /** True when the walk stopped at `MAX_TEMPLATE_MARKERS`. */
  readonly truncated: boolean;
}

export interface CollectTemplateMarkersOptions {
  /** A lower marker cap. Values above `MAX_TEMPLATE_MARKERS` use that cap. */
  readonly maxMarkers?: number;
  /** False turns the `{{ path }}` keyword scan off. On by default. */
  readonly keywords?: boolean;
}

/** The story parts in reading order: the main document, then its headers and footers. */
export function templateStoryParts(pkg: OoxmlPackage): readonly {
  readonly story: TemplateStory;
  readonly part: OoxmlPart;
  /** The relationship id of a header or footer part. Absent for the body. */
  readonly rId?: string;
}[] {
  const stories: { story: TemplateStory; part: OoxmlPart; rId?: string }[] = [];
  const main = pkg.parts.get(pkg.mainDocumentPart);
  if (main) stories.push({ story: 'body', part: main });
  const seen = new Set<string>([pkg.mainDocumentPart]);
  for (const record of pkg.relationships.get(pkg.mainDocumentPart) ?? []) {
    const story: TemplateStory | null =
      record.type === HEADER_REL_TYPE
        ? 'header'
        : record.type === FOOTER_REL_TYPE
          ? 'footer'
          : null;
    if (story === null) continue;
    const resolved = resolveRelationship(record);
    if (resolved.mode !== 'Internal' || !resolved.target.ok) continue;
    const name = resolved.target.partName;
    if (seen.has(name)) continue;
    const part = pkg.parts.get(name);
    if (!part) continue;
    seen.add(name);
    stories.push({ story, part, rId: record.id });
  }
  return stories;
}

/** The collection of each package object, for each option set: one walk for each revision. */
const packageCollections = new WeakMap<OoxmlPackage, Map<string, TemplateMarkerCollection>>();

/**
 * Collect every `dx:` marker of a template package, in document order: the body first, then
 * the header and footer parts in the order the main document relates them.
 *
 * The result is the same object for the same package and options, so the designer outline and
 * live validation share one walk for each revision. Each unit of the tree reuses its walk of an
 * earlier revision when the unit object did not change (`template-marker-walk.ts`).
 */
export function collectTemplateMarkers(
  pkg: OoxmlPackage,
  options: CollectTemplateMarkersOptions = {}
): TemplateMarkerCollection {
  const cap = Math.max(
    0,
    Math.min(options.maxMarkers ?? MAX_TEMPLATE_MARKERS, MAX_TEMPLATE_MARKERS)
  );
  const scanKeywords = options.keywords !== false;
  const optionsKey = `${cap}:${scanKeywords ? 1 : 0}`;
  let collections = packageCollections.get(pkg);
  const known = collections?.get(optionsKey);
  if (known) return known;

  const sink = new MarkerSink(cap, scanKeywords);
  for (const { story, part } of templateStoryParts(pkg)) {
    if (sink.truncated) break;
    sink.story = story;
    sink.partName = part.name;
    walkStoryRoot(sink, part.root);
  }

  const collection = sink.collection();
  if (!collections) {
    collections = new Map();
    packageCollections.set(pkg, collections);
  }
  collections.set(optionsKey, collection);
  return collection;
}
