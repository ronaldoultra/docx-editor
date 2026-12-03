// The marker collector: every `dx:` content control in the body, header, and footer stories.
//
// `validateTemplate` and `fillTemplate` call this one walk, so a template that validates cannot
// fill differently (design D7). The walk reports facts: each marker with its kind, path, story,
// control level, enclosing markers, and, for a list, its prototype. It reports only the
// problems that the walk itself finds: a bad tag, too many markers, and a vertical merge that
// crosses the edge of a row band. The other structural rules read these facts (task 2.7).
//
// The template is attacker-controlled. The walk visits each node once, stops at
// `MAX_TEMPLATE_MARKERS`, descends no deeper than the store's content control nesting bound,
// and resolves only internal header and footer relationships of the main document part.

import {
  MAX_CONTENT_CONTROL_NESTING,
  contentControlContentNodeOf,
  contentControlLevelOf,
  contentControlPropertiesOf,
  repeatingSectionItemsOf,
  type ContentControlKind,
  type ContentControlLevel,
} from '../store/package/content-control-nodes.ts';
import { WML_NAMESPACE_URI } from '../store/package/ooxml-shared.ts';
import type {
  OoxmlContentControlNode,
  OoxmlNode,
  OoxmlParagraphNode,
  OoxmlPart,
  OoxmlTableRowNode,
} from '../store/package/ooxml-tree.ts';
import type { OoxmlPackage } from '../store/package/ooxml-package.ts';
import { resolveRelationship } from '../store/package/relationships.ts';
import { scanParagraphKeywords } from './template-keywords.ts';
import {
  TEMPLATE_TAG_PREFIX,
  parseTemplateTag,
  type TemplateDataPath,
  type TemplateMarkerKind,
} from './template-tag.ts';

/** The most markers a template can hold. The walk stops at the next one. */
export const MAX_TEMPLATE_MARKERS = 10_000;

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
 * A `dx:` content control whose tag cannot be read: an unknown kind (`invalid-tag`) or a path
 * that does not parse (`invalid-path`). It is no marker, so fill and validation skip it, but a
 * designer lists it so that the person can fix or remove it.
 */
export interface TemplateInvalidControl {
  readonly code: 'invalid-tag' | 'invalid-path';
  readonly tag: string;
  /** The marker kind that the tag names, when the kind is known (an `invalid-path`). */
  readonly kind?: TemplateMarkerKind;
  /** The path part of the tag as written, after `dx:<kind>:`, or `''` when it has none. */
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

function isWml(node: OoxmlNode, localName: string): boolean {
  return (
    node.kind !== 'textValue' &&
    node.namespaceUri === WML_NAMESPACE_URI &&
    node.localName === localName
  );
}

function wmlVal(node: OoxmlNode): string | undefined {
  if (node.kind === 'textValue') return undefined;
  for (const attribute of node.attributes) {
    if (attribute.localName === 'val' && attribute.namespaceUri === WML_NAMESPACE_URI) {
      return attribute.value;
    }
  }
  return undefined;
}

/** The children of a control's content, or an empty list. */
function contentChildren(control: OoxmlNode): readonly OoxmlNode[] {
  return contentControlContentNodeOf(control)?.children ?? [];
}

/**
 * The rows under `nodes`, with row-level and cell-level controls flattened. Bounded by the
 * store's control nesting depth.
 */
function flattenRows(nodes: readonly OoxmlNode[], rows: OoxmlTableRowNode[], depth = 0): void {
  if (depth > MAX_CONTENT_CONTROL_NESTING) return;
  for (const node of nodes) {
    if (node.kind === 'tableRow') rows.push(node);
    else if (node.kind === 'contentControl') flattenRows(contentChildren(node), rows, depth + 1);
  }
}

/** The cells of a row, with cell-level controls flattened. */
function rowCells(nodes: readonly OoxmlNode[], cells: OoxmlNode[], depth = 0): void {
  if (depth > MAX_CONTENT_CONTROL_NESTING) return;
  for (const node of nodes) {
    if (node.kind === 'tableCell') cells.push(node);
    else if (node.kind === 'contentControl') rowCells(contentChildren(node), cells, depth + 1);
  }
}

/** True when a cell of the row continues a vertical merge from the row above. */
function rowContinuesVerticalMerge(row: OoxmlTableRowNode): boolean {
  const cells: OoxmlNode[] = [];
  rowCells(row.children, cells);
  for (const cell of cells) {
    if (cell.kind === 'textValue') continue;
    const tcPr = cell.children.find((child) => isWml(child, 'tcPr'));
    if (!tcPr || tcPr.kind === 'textValue') continue;
    const vMerge = tcPr.children.find((child) => isWml(child, 'vMerge'));
    if (!vMerge) continue;
    // ECMA-376 §17.4.85: no `w:val` means `continue`.
    const value = wmlVal(vMerge);
    if (value === undefined || value === 'continue') return true;
  }
  return false;
}

/** A table's rows in order, with controls flattened, and each row's position. */
interface TableRows {
  readonly rows: readonly OoxmlTableRowNode[];
  readonly position: ReadonlyMap<OoxmlTableRowNode, number>;
  readonly continues: (index: number) => boolean;
}

function tableRowsOf(table: OoxmlNode): TableRows {
  const rows: OoxmlTableRowNode[] = [];
  if (table.kind !== 'textValue') flattenRows(table.children, rows);
  const position = new Map<OoxmlTableRowNode, number>();
  rows.forEach((row, index) => position.set(row, index));
  const memo = new Map<number, boolean>();
  return {
    rows,
    position,
    continues(index) {
      const row = rows[index];
      if (!row) return false;
      let value = memo.get(index);
      if (value === undefined) {
        value = rowContinuesVerticalMerge(row);
        memo.set(index, value);
      }
      return value;
    },
  };
}

/**
 * True when a vertical merge crosses the top or bottom edge of a band: the first band row
 * continues a merge from above, or the row after the band continues a merge from inside it.
 */
function bandCrossesVerticalMerge(table: TableRows, band: readonly OoxmlTableRowNode[]): boolean {
  const first = band[0];
  const last = band.at(-1);
  if (!first || !last) return false;
  const start = table.position.get(first);
  const end = table.position.get(last);
  if (start === undefined || end === undefined) return false;
  return table.continues(start) || table.continues(end + 1);
}

function prototypeOf(
  control: OoxmlContentControlNode,
  controlType: ContentControlKind
): TemplateListPrototype {
  if (controlType === 'repeatingSection') {
    const items = repeatingSectionItemsOf(control);
    const nodes = items[0] ? contentChildren(items[0]) : [];
    const rows: OoxmlTableRowNode[] = [];
    flattenRows(nodes, rows);
    return { form: 'repeatingSection', itemCount: items.length, nodes, rows };
  }
  const nodes = contentChildren(control);
  const rows: OoxmlTableRowNode[] = [];
  flattenRows(nodes, rows);
  return { form: 'content', itemCount: 1, nodes, rows };
}

/** The path part of a `dx:<kind>:<path>` tag as written, or `''` when it has none. */
function writtenPathOfTag(tag: string): string {
  const rest = tag.slice(TEMPLATE_TAG_PREFIX.length);
  const colon = rest.indexOf(':');
  return colon < 0 ? '' : rest.slice(colon + 1);
}

interface Frame {
  readonly marker: TemplateMarker | null;
  readonly listDepth: number;
  readonly depth: number;
  readonly controlDepth: number;
  readonly table: TableRows | null;
}

/**
 * Collect every `dx:` marker of a template package, in document order: the body first, then
 * the header and footer parts in the order the main document relates them.
 */
export function collectTemplateMarkers(
  pkg: OoxmlPackage,
  options: CollectTemplateMarkersOptions = {}
): TemplateMarkerCollection {
  const cap = Math.max(
    0,
    Math.min(options.maxMarkers ?? MAX_TEMPLATE_MARKERS, MAX_TEMPLATE_MARKERS)
  );
  const markers: TemplateMarker[] = [];
  const problems: TemplateCollectProblem[] = [];
  const invalidControls: TemplateInvalidControl[] = [];
  const tables = new WeakMap<OoxmlNode, TableRows>();
  const markerByNode = new Map<OoxmlContentControlNode, TemplateControlMarker>();
  const scanKeywords = options.keywords !== false;
  let truncated = false;

  /** Add the keywords of a paragraph, after the controls inside it. */
  const visitKeywords = (
    paragraph: OoxmlParagraphNode,
    frame: Frame,
    story: TemplateStory,
    partName: string
  ): void => {
    const { keywords, invalid } = scanParagraphKeywords(paragraph);
    for (const candidate of invalid) {
      problems.push({
        code: 'invalid-keyword',
        severity: 'warning',
        partName,
        paragraphId: paragraph.id,
        start: candidate.start,
        end: candidate.end,
        detail: candidate.detail,
      });
    }
    for (const keyword of keywords) {
      if (markers.length >= cap) {
        truncated = true;
        problems.push({ code: 'too-many-markers', severity: 'error', partName });
        return;
      }
      // The innermost marker control around the keyword in its paragraph, else the frame's.
      let parent: TemplateMarker | null = frame.marker;
      for (let index = keyword.controls.length - 1; index >= 0; index -= 1) {
        const enclosing = markerByNode.get(keyword.controls[index]!);
        if (enclosing) {
          parent = enclosing;
          break;
        }
      }
      markers.push(
        Object.freeze({
          form: 'keyword',
          kind: 'keyword',
          index: markers.length,
          path: keyword.path,
          story,
          partName,
          parent: parent?.index ?? null,
          depth: parent ? parent.depth + 1 : 0,
          listDepth: parent?.listDepth ?? 0,
          paragraph,
          start: keyword.start,
          end: keyword.end,
          text: keyword.text,
        } satisfies TemplateKeywordMarker)
      );
    }
  };

  const visitControl = (
    control: OoxmlContentControlNode,
    frame: Frame,
    story: TemplateStory,
    partName: string
  ): void => {
    const properties = contentControlPropertiesOf(control);
    const tag = properties.tag ?? '';
    const parsed = parseTemplateTag(tag);
    const controlFrame: Frame = { ...frame, controlDepth: frame.controlDepth + 1 };

    if (parsed.status !== 'marker') {
      if (parsed.status === 'unknown-kind' || parsed.status === 'invalid-path') {
        invalidControls.push(
          Object.freeze({
            code: parsed.status === 'unknown-kind' ? 'invalid-tag' : 'invalid-path',
            tag,
            ...(parsed.status === 'invalid-path' ? { kind: parsed.kind } : {}),
            path: writtenPathOfTag(tag),
            node: control,
            level: contentControlLevelOf(control),
            story,
            partName,
            parent: frame.marker?.index ?? null,
            before: markers.length,
          })
        );
      }
      if (parsed.status === 'unknown-kind') {
        problems.push({
          code: 'invalid-tag',
          severity: 'error',
          partName,
          tag,
          nodeId: control.id,
          detail: parsed.kind,
        });
      } else if (parsed.status === 'invalid-path') {
        problems.push({
          code: 'invalid-path',
          severity: 'error',
          partName,
          tag,
          nodeId: control.id,
          detail: parsed.reason,
        });
      }
      walkChildren(control.children, controlFrame, story, partName);
      return;
    }

    if (markers.length >= cap) {
      truncated = true;
      problems.push({
        code: 'too-many-markers',
        severity: 'error',
        partName,
        tag,
        nodeId: control.id,
      });
      return;
    }

    const level = contentControlLevelOf(control);
    const listDepth = frame.listDepth + (parsed.kind === 'list' ? 1 : 0);
    const prototype = parsed.kind === 'list' ? prototypeOf(control, properties.type) : undefined;
    const marker: TemplateControlMarker = Object.freeze({
      form: 'control',
      index: markers.length,
      tag,
      kind: parsed.kind,
      path: parsed.path,
      story,
      partName,
      node: control,
      controlType: properties.type,
      level,
      parent: frame.marker?.index ?? null,
      depth: frame.depth,
      listDepth,
      ...(prototype ? { prototype: Object.freeze(prototype) } : {}),
    });
    markers.push(marker);
    markerByNode.set(control, marker);

    // A row-level band must not cut a vertical merge: its copies would merge into each other.
    if (level === 'row' && parsed.kind !== 'field' && parsed.kind !== 'image' && frame.table) {
      const band: OoxmlTableRowNode[] = [];
      flattenRows(contentChildren(control), band);
      if (bandCrossesVerticalMerge(frame.table, band)) {
        problems.push({
          code: 'unsupported-prototype-content',
          severity: 'error',
          partName,
          tag,
          nodeId: control.id,
          marker: marker.index,
          detail: 'vertical-merge-crosses-band',
        });
      }
    }

    const inner: Frame = {
      ...controlFrame,
      marker,
      listDepth,
      depth: frame.depth + 1,
    };
    // For a repeating section, walk only the first item: the others are not the prototype.
    if (prototype?.form === 'repeatingSection') {
      const first = repeatingSectionItemsOf(control)[0];
      if (first) walkChildren([first], inner, story, partName);
      return;
    }
    walkChildren(control.children, inner, story, partName);
  };

  const walkChildren = (
    children: readonly OoxmlNode[],
    frame: Frame,
    story: TemplateStory,
    partName: string
  ): void => {
    for (const child of children) {
      if (truncated) return;
      if (child.kind === 'textValue') continue;
      if (child.kind === 'contentControl') {
        if (frame.controlDepth >= MAX_CONTENT_CONTROL_NESTING) continue;
        visitControl(child, frame, story, partName);
        continue;
      }
      if (child.kind === 'table') {
        let rows = tables.get(child);
        if (!rows) {
          rows = tableRowsOf(child);
          tables.set(child, rows);
        }
        walkChildren(child.children, { ...frame, table: rows }, story, partName);
        continue;
      }
      // A cell starts a new story for nested tables: its own tables replace the frame's.
      walkChildren(
        child.children,
        child.kind === 'tableCell' ? { ...frame, table: null } : frame,
        story,
        partName
      );
      if (child.kind === 'paragraph' && scanKeywords && !truncated) {
        visitKeywords(child, frame, story, partName);
      }
    }
  };

  for (const { story, part } of templateStoryParts(pkg)) {
    if (truncated) break;
    walkChildren(
      [part.root],
      { marker: null, listDepth: 0, depth: 0, controlDepth: 0, table: null },
      story,
      part.name
    );
  }

  return Object.freeze({
    markers: Object.freeze(markers),
    invalidControls: Object.freeze(invalidControls),
    problems: Object.freeze(problems),
    truncated,
  });
}
