// The walk of the marker collector (`template-markers.ts`), with a cache for each unit of the
// tree (`report-designer-priorities` design D1).
//
// A unit is a table, a table cell, and, outside a table row context, a paragraph or a content
// control. The walk of a unit does not depend on where it sits, except for the enclosing marker,
// the marker depths, and the control nesting depth. So the walk of each unit object is kept with
// indexes and depths relative to its frame, and placed again at each use. The store keeps the
// units that an edit did not change by identity, so a text edit walks again only the units on
// the path from the story root to the edited paragraph. Their unchanged siblings come from the
// cache.
//
// Two rules keep the result equal to one walk of the whole tree:
//
// - A row-level control checks the rows of its table around its band, so a content control or
//   a paragraph is a unit only where the frame has no table. A cell and a table start their own
//   table frame, so they are always units.
// - The keywords of a paragraph find their enclosing controls among the markers of that
//   paragraph, so the walk inside a paragraph uses no unit.
//
// A unit whose markers would pass the marker cap is walked in place, so the walk stops at the
// same marker as before.
//
// An `mc:AlternateContent` gives the markers of its live branch only (`template-mc-branch.ts`).
// The choice of the branch depends on the namespace bindings above it, so the cache key of a
// unit holds the key of the scope that the unit inherits.

import {
  MAX_CONTENT_CONTROL_NESTING,
  contentControlContentNodeOf,
  contentControlLevelOf,
  contentControlPropertiesOf,
  repeatingSectionItemsOf,
  type ContentControlKind,
} from '../store/package/content-control-nodes.ts';
import { WML_NAMESPACE_URI } from '../store/package/ooxml-shared.ts';
import type {
  OoxmlContentControlNode,
  OoxmlNode,
  OoxmlParagraphNode,
  OoxmlTableRowNode,
} from '../store/package/ooxml-tree.ts';
import { scanParagraphKeywords } from './template-keywords.ts';
import {
  liveMcBranchOf,
  rootTemplateNamespaceScope,
  templateNamespaceScopeKey,
  templateNamespaceScopeOf,
  type TemplateNamespaceScope,
} from './template-mc-branch.ts';
import type {
  TemplateCollectProblem,
  TemplateControlMarker,
  TemplateInvalidControl,
  TemplateKeywordMarker,
  TemplateListPrototype,
  TemplateMarker,
  TemplateMarkerCollection,
  TemplateStory,
} from './template-markers.ts';
import { TEMPLATE_TAG_PREFIX, parseTemplateTag, type TemplateMarkerKind } from './template-tag.ts';

/** True for the kinds that can repeat or remove a band of rows: list and the conditions. */
function isBandKind(kind: TemplateMarkerKind): boolean {
  return kind === 'list' || kind === 'if' || kind === 'unless';
}

/** The most markers a template can hold. The walk stops at the next one. */
export const MAX_TEMPLATE_MARKERS = 10_000;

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

/** The rows of each table object. They depend only on the table. */
const tableRows = new WeakMap<OoxmlNode, TableRows>();

function tableRowsOf(table: OoxmlNode): TableRows {
  const cached = tableRows.get(table);
  if (cached) return cached;
  const rows: OoxmlTableRowNode[] = [];
  if (table.kind !== 'textValue') flattenRows(table.children, rows);
  const position = new Map<OoxmlTableRowNode, number>();
  rows.forEach((row, index) => position.set(row, index));
  const memo = new Map<number, boolean>();
  const result: TableRows = {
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
  tableRows.set(table, result);
  return result;
}

/** The band rows of each row-level control object. */
const bandRows = new WeakMap<OoxmlContentControlNode, readonly OoxmlTableRowNode[]>();

function bandRowsOf(control: OoxmlContentControlNode): readonly OoxmlTableRowNode[] {
  let band = bandRows.get(control);
  if (!band) {
    const rows: OoxmlTableRowNode[] = [];
    flattenRows(contentChildren(control), rows);
    band = rows;
    bandRows.set(control, band);
  }
  return band;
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

/** The prototype of each list control object, for its control type. */
const prototypes = new WeakMap<
  OoxmlContentControlNode,
  { readonly type: ContentControlKind; readonly prototype: TemplateListPrototype }
>();

function prototypeOf(
  control: OoxmlContentControlNode,
  controlType: ContentControlKind
): TemplateListPrototype {
  const cached = prototypes.get(control);
  if (cached?.type === controlType) return cached.prototype;
  let prototype: TemplateListPrototype;
  if (controlType === 'repeatingSection') {
    const items = repeatingSectionItemsOf(control);
    const nodes = items[0] ? contentChildren(items[0]) : [];
    const rows: OoxmlTableRowNode[] = [];
    flattenRows(nodes, rows);
    prototype = { form: 'repeatingSection', itemCount: items.length, nodes, rows };
  } else {
    const nodes = contentChildren(control);
    const rows: OoxmlTableRowNode[] = [];
    flattenRows(nodes, rows);
    prototype = { form: 'content', itemCount: 1, nodes, rows };
  }
  prototype = Object.freeze(prototype);
  prototypes.set(control, { type: controlType, prototype });
  return prototype;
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
  /** True inside a paragraph: its keywords need the markers of its controls in place. */
  readonly inParagraph: boolean;
  /** The namespace bindings in effect, for the live branch of an `mc:AlternateContent`. */
  readonly scope: TemplateNamespaceScope;
  /** The key of `scope`, for the unit cache. */
  readonly scopeKey: number;
}

/** The frame at the top of a story, and of the walk of a unit. */
function topFrame(
  controlDepth: number,
  scope: TemplateNamespaceScope = rootTemplateNamespaceScope()
): Frame {
  return {
    marker: null,
    listDepth: 0,
    depth: 0,
    controlDepth,
    table: null,
    inParagraph: false,
    scope,
    scopeKey: templateNamespaceScopeKey(scope),
  };
}

/** What a walk collects. One sink spans every story part of a package. */
export class MarkerSink {
  readonly markers: TemplateMarker[] = [];
  readonly problems: TemplateCollectProblem[] = [];
  readonly invalidControls: TemplateInvalidControl[] = [];
  readonly markerByNode = new Map<OoxmlContentControlNode, TemplateControlMarker>();
  truncated = false;
  story: TemplateStory = 'body';
  partName = '';

  constructor(
    readonly cap: number,
    readonly scanKeywords: boolean
  ) {}

  collection(): TemplateMarkerCollection {
    return Object.freeze({
      markers: Object.freeze(this.markers),
      invalidControls: Object.freeze(this.invalidControls),
      problems: Object.freeze(this.problems),
      truncated: this.truncated,
    });
  }
}

/** Counts the unit walks, so tests can check that the cache skips unchanged units. */
export const templateMarkerWalks = { units: 0 };

/** A unit walk placed in a frame, after `offset` markers. */
interface Placement {
  readonly offset: number;
  readonly parent: number | null;
  readonly depth: number;
  readonly listDepth: number;
  readonly collection: TemplateMarkerCollection;
}

/** The walk of one unit relative to its frame, and its last placement. */
interface UnitEntry {
  readonly own: TemplateMarkerCollection;
  placed: Placement | null;
}

/**
 * The walks of each unit object, for each story, part, keyword setting, control depth, and
 * inherited namespace scope.
 */
const unitWalks = new WeakMap<OoxmlNode, Map<string, UnitEntry>>();

function isUnit(node: OoxmlNode, frame: Frame): boolean {
  if (frame.inParagraph) return false;
  if (node.kind === 'table' || node.kind === 'tableCell') return true;
  return frame.table === null && (node.kind === 'paragraph' || node.kind === 'contentControl');
}

/** Place a relative walk in a frame: shift its indexes, its parents, and its depths. */
function place(
  own: TemplateMarkerCollection,
  offset: number,
  parent: number | null,
  depth: number,
  listDepth: number
): TemplateMarkerCollection {
  if (offset === 0 && parent === null && depth === 0 && listDepth === 0) return own;
  const parentOf = (index: number | null) => (index === null ? parent : index + offset);
  return Object.freeze({
    markers: Object.freeze(
      own.markers.map((marker) =>
        Object.freeze({
          ...marker,
          index: marker.index + offset,
          parent: parentOf(marker.parent),
          depth: marker.depth + depth,
          listDepth: marker.listDepth + listDepth,
        })
      )
    ),
    invalidControls: Object.freeze(
      own.invalidControls.map((control) =>
        Object.freeze({
          ...control,
          parent: parentOf(control.parent),
          before: control.before + offset,
        })
      )
    ),
    problems: Object.freeze(
      own.problems.map((problem) =>
        problem.marker === undefined
          ? problem
          : Object.freeze({ ...problem, marker: problem.marker + offset })
      )
    ),
    truncated: own.truncated,
  });
}

function visitUnit(sink: MarkerSink, node: OoxmlNode, frame: Frame): void {
  const key =
    `${sink.story}\n${sink.partName}\n${sink.scanKeywords ? 1 : 0}\n${frame.controlDepth}` +
    `\n${frame.scopeKey}`;
  let byKey = unitWalks.get(node);
  let entry = byKey?.get(key);
  if (!entry) {
    templateMarkerWalks.units += 1;
    const unit = new MarkerSink(MAX_TEMPLATE_MARKERS, sink.scanKeywords);
    unit.story = sink.story;
    unit.partName = sink.partName;
    visitNode(unit, node, topFrame(frame.controlDepth, frame.scope));
    entry = { own: unit.collection(), placed: null };
    if (!byKey) {
      byKey = new Map();
      unitWalks.set(node, byKey);
    }
    byKey.set(key, entry);
  }
  const { own } = entry;
  const offset = sink.markers.length;
  if (own.truncated || offset + own.markers.length > sink.cap) {
    // The cap stops the walk in this unit: walk it in place.
    visitNode(sink, node, frame);
    return;
  }
  if (own.markers.length === 0 && own.problems.length === 0 && own.invalidControls.length === 0) {
    return;
  }
  const parent = frame.marker?.index ?? null;
  const placed = entry.placed;
  let collection: TemplateMarkerCollection;
  if (
    placed &&
    placed.offset === offset &&
    placed.parent === parent &&
    placed.depth === frame.depth &&
    placed.listDepth === frame.listDepth
  ) {
    collection = placed.collection;
  } else {
    collection = place(own, offset, parent, frame.depth, frame.listDepth);
    entry.placed = {
      offset,
      parent,
      depth: frame.depth,
      listDepth: frame.listDepth,
      collection,
    };
  }
  for (const marker of collection.markers) sink.markers.push(marker);
  for (const control of collection.invalidControls) sink.invalidControls.push(control);
  for (const problem of collection.problems) sink.problems.push(problem);
}

/** Add the keywords of a paragraph, after the controls inside it. */
function visitKeywords(sink: MarkerSink, paragraph: OoxmlParagraphNode, frame: Frame): void {
  const { markers, problems, partName, story } = sink;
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
    if (markers.length >= sink.cap) {
      sink.truncated = true;
      problems.push({ code: 'too-many-markers', severity: 'error', partName });
      return;
    }
    // The innermost marker control around the keyword in its paragraph, else the frame's.
    let parent: TemplateMarker | null = frame.marker;
    for (let index = keyword.controls.length - 1; index >= 0; index -= 1) {
      const enclosing = sink.markerByNode.get(keyword.controls[index]!);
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
        depth: parent ? parent.depth + 1 : frame.depth,
        listDepth: parent?.listDepth ?? frame.listDepth,
        paragraph,
        start: keyword.start,
        end: keyword.end,
        text: keyword.text,
      } satisfies TemplateKeywordMarker)
    );
  }
}

function visitControl(sink: MarkerSink, control: OoxmlContentControlNode, frame: Frame): void {
  const { markers, problems, partName, story } = sink;
  const properties = contentControlPropertiesOf(control);
  const tag = properties.tag ?? '';
  const parsed = parseTemplateTag(tag);
  const controlFrame: Frame = { ...frame, controlDepth: frame.controlDepth + 1 };

  if (parsed.status !== 'marker') {
    if (parsed.status !== 'not-marker') {
      sink.invalidControls.push(
        Object.freeze({
          code: parsed.status === 'unknown-kind' ? 'invalid-tag' : parsed.status,
          tag,
          ...(parsed.status === 'unknown-kind' ? {} : { kind: parsed.kind }),
          // A comparison that does not parse is not part of the path.
          path:
            parsed.status === 'invalid-comparison'
              ? parsed.path.text
              : parsed.status === 'unknown-system-field'
                ? parsed.name
                : writtenPathOfTag(tag),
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
    } else if (parsed.status === 'invalid-comparison') {
      problems.push({
        code: 'invalid-comparison',
        severity: 'error',
        partName,
        tag,
        nodeId: control.id,
        detail: parsed.reason,
      });
    } else if (parsed.status === 'unknown-system-field') {
      problems.push({
        code: 'unknown-system-field',
        severity: 'error',
        partName,
        tag,
        nodeId: control.id,
        detail: parsed.name,
      });
    }
    walkChildren(sink, control.children, controlFrame);
    return;
  }

  if (markers.length >= sink.cap) {
    sink.truncated = true;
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
    ...(prototype ? { prototype } : {}),
    ...(parsed.comparison ? { comparison: parsed.comparison } : {}),
  });
  markers.push(marker);
  sink.markerByNode.set(control, marker);

  // A row-level band must not cut a vertical merge: its copies would merge into each other.
  if (level === 'row' && isBandKind(parsed.kind) && frame.table) {
    if (bandCrossesVerticalMerge(frame.table, bandRowsOf(control))) {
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

  const inner: Frame = { ...controlFrame, marker, listDepth, depth: frame.depth + 1 };
  // For a repeating section, walk only the first item: the others are not the prototype.
  if (prototype?.form === 'repeatingSection') {
    const first = repeatingSectionItemsOf(control)[0];
    if (first) walkChildren(sink, [first], inner);
    return;
  }
  walkChildren(sink, control.children, inner);
}

/** Walk one node in place. */
function visitNode(sink: MarkerSink, node: OoxmlNode, inherited: Frame): void {
  if (node.kind === 'textValue') return;
  const scope = templateNamespaceScopeOf(inherited.scope, node);
  const frame =
    scope === inherited.scope
      ? inherited
      : { ...inherited, scope, scopeKey: templateNamespaceScopeKey(scope) };
  // Only the live copy of a text box story, or of any other alternate content, gives markers.
  const branch = liveMcBranchOf(node, scope);
  if (branch !== undefined) {
    if (branch) walkChildren(sink, [branch], frame);
    return;
  }
  if (node.kind === 'contentControl') {
    if (frame.controlDepth < MAX_CONTENT_CONTROL_NESTING) visitControl(sink, node, frame);
    return;
  }
  if (node.kind === 'table') {
    walkChildren(sink, node.children, { ...frame, table: tableRowsOf(node) });
    return;
  }
  if (node.kind === 'paragraph') {
    walkChildren(sink, node.children, { ...frame, inParagraph: true });
    if (sink.scanKeywords && !sink.truncated) visitKeywords(sink, node, frame);
    return;
  }
  // A cell starts a new story for nested tables: its own tables replace the frame's.
  walkChildren(sink, node.children, node.kind === 'tableCell' ? { ...frame, table: null } : frame);
}

function walkChildren(sink: MarkerSink, children: readonly OoxmlNode[], frame: Frame): void {
  for (const child of children) {
    if (sink.truncated) return;
    if (child.kind === 'textValue') continue;
    if (child.kind === 'contentControl' && frame.controlDepth >= MAX_CONTENT_CONTROL_NESTING) {
      continue;
    }
    if (isUnit(child, frame)) visitUnit(sink, child, frame);
    else visitNode(sink, child, frame);
  }
}

/** Walk the root of one story part into the sink. */
export function walkStoryRoot(sink: MarkerSink, root: OoxmlNode): void {
  walkChildren(sink, [root], topFrame(0));
}
