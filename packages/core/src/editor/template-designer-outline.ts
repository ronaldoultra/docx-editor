// The marker outline of the template designer (`report-template-designer` §3.2).
//
// The outline is the marker collection of `collectTemplateMarkers`, the same walk that
// validation and the fill read, with what a designer pane needs on top: the list scope of each
// marker, its nearest enclosing list, and a selection that the editor can select. It reads only
// type imports from the template lane, so the lane still loads through `import()` only.

import type { SemanticSelection } from '../layout/semantic-interaction.ts';
import {
  contentControlLevelOf,
  type ContentControlLevel,
} from '../store/package/content-control-nodes.ts';
import { contentControlContentChildren } from '../store/package/content-control-walk.ts';
import { parentNodeOf } from '../store/package/ooxml-edit.ts';
import type {
  OoxmlContentControlNode,
  OoxmlNode,
  OoxmlParagraphNode,
  OoxmlPart,
} from '../store/package/ooxml-tree.ts';
import type { OoxmlPackage } from '../store/package/ooxml-package.ts';
import { paragraphLength } from '../store/store/tree-op-segments.ts';
import type {
  TemplateDataPath,
  TemplateMarker,
  TemplateMarkerCollection,
  TemplateMarkerKind,
  TemplateStory,
} from '../template/index.ts';
import { inlineControlRangesOf } from './inline-control-ranges.ts';

/** One entry of the marker outline. */
export interface TemplateOutlineEntry {
  /** The position of the marker in the outline, in document order. */
  readonly index: number;
  /** `control` for a `dx:` content control, `keyword` for a `{{ path }}` text. */
  readonly form: 'control' | 'keyword';
  /**
   * The marker kind. `invalid` is a `dx:` control whose tag cannot be read: it is no marker,
   * so fill skips it, and the outline lists it so that a retag can fix it.
   */
  readonly kind: TemplateMarkerKind | 'keyword' | 'invalid';
  /** Why an `invalid` entry is invalid: the validation problem code of its control. */
  readonly problem?: 'invalid-tag' | 'invalid-path' | 'invalid-comparison' | 'unknown-system-field';
  /** The kind that the tag of an `invalid` entry names, when it is a known kind. */
  readonly taggedKind?: TemplateMarkerKind;
  /** The data path as written, with a `$.` prefix when it has one. */
  readonly path: string;
  /**
   * The comparison of a `dx:if` or `dx:unless` control as the tag writes it, such as `<0` or
   * `="CANCELADA"`. Absent for a truthy test. An `invalid-comparison` entry holds the text that
   * does not parse.
   */
  readonly comparison?: string;
  /** The control level. A keyword is `inline`. */
  readonly level: ContentControlLevel;
  readonly story: TemplateStory;
  readonly partName: string;
  /** The list scope the path resolves in, such as `dias[].vendas[]`, or `''` at the root. */
  readonly scope: string;
  /** The outline `index` of the nearest enclosing marker, or null at the top. */
  readonly parent: number | null;
  /** The outline `index` of the nearest enclosing `dx:list` marker, or null outside every list. */
  readonly parentList: number | null;
  /** The control node id, or the paragraph id of a keyword. */
  readonly nodeId: string;
  /** The `w:tag` of a control. */
  readonly tag?: string;
  /** The content of the control, or the keyword text. Null when it holds no paragraph. */
  readonly selection: SemanticSelection | null;
}

/** The deepest climb from an inline control to its paragraph. */
const MAX_INLINE_CLIMB = 64;

/** Join list paths into a scope. A root path (`$.`) resets the scope to its own segments. */
export function joinListScope(paths: readonly TemplateDataPath[]): string {
  let scope = '';
  for (const path of paths) {
    const own = `${path.segments.join('.')}[]`;
    scope = path.root || scope === '' ? own : `${scope}.${own}`;
  }
  return scope;
}

/** The first and last paragraphs under `nodes`, in document order, with an explicit stack. */
function edgeParagraphs(
  nodes: readonly OoxmlNode[]
): { first: OoxmlParagraphNode; last: OoxmlParagraphNode } | null {
  let first: OoxmlParagraphNode | null = null;
  let last: OoxmlParagraphNode | null = null;
  const stack: OoxmlNode[] = [...nodes].reverse();
  for (let node = stack.pop(); node; node = stack.pop()) {
    if (node.kind === 'textValue') continue;
    if (node.kind === 'paragraph') {
      first ??= node;
      last = node;
      continue;
    }
    for (let index = node.children.length - 1; index >= 0; index -= 1) {
      stack.push(node.children[index]!);
    }
  }
  return first && last ? { first, last } : null;
}

/** The model range of an inline control inside its paragraph. */
function inlineSelection(part: OoxmlPart, controlId: string): SemanticSelection | null {
  let id = controlId;
  for (let depth = 0; depth < MAX_INLINE_CLIMB; depth += 1) {
    const parent = parentNodeOf(part, id);
    if (!parent) return null;
    if (parent.kind === 'paragraph') {
      const range = inlineControlRangesOf(parent).find((entry) => entry.control.id === controlId);
      if (!range) return null;
      return {
        anchor: { paragraphId: parent.id, offset: range.start },
        head: { paragraphId: parent.id, offset: range.end },
      };
    }
    id = parent.id;
  }
  return null;
}

/**
 * The content of a control in `part`, as the editor selects it: the model range of an inline
 * control, or its first to last paragraph. Null when it holds no paragraph.
 */
export function controlSelection(
  part: OoxmlPart,
  control: OoxmlContentControlNode
): SemanticSelection | null {
  if (contentControlLevelOf(control) === 'inline') return inlineSelection(part, control.id);
  const edges = edgeParagraphs(contentControlContentChildren(control));
  if (!edges) return null;
  return {
    anchor: { paragraphId: edges.first.id, offset: 0 },
    head: { paragraphId: edges.last.id, offset: paragraphLength(edges.last) },
  };
}

/** The selection of a marker: the content of its control, or the text of its keyword. */
export function markerSelection(
  pkg: OoxmlPackage,
  marker: TemplateMarker
): SemanticSelection | null {
  if (marker.form === 'keyword') {
    const paragraphId = marker.paragraph.id;
    return {
      anchor: { paragraphId, offset: marker.start },
      head: { paragraphId, offset: marker.end },
    };
  }
  const part = pkg.parts.get(marker.partName);
  return part ? controlSelection(part, marker.node) : null;
}

/**
 * The comparison text of a condition tag: what follows `dx:<kind>:<path>`. Undefined when the
 * tag has nothing after the path, and for a kind that takes no comparison.
 */
/** `{ [key]: value }`, or `{}` when the value is undefined. */
function optional<Key extends string>(
  key: Key,
  value: string | undefined
): { readonly [K in Key]?: string } {
  return (value === undefined ? {} : { [key]: value }) as { readonly [K in Key]?: string };
}

function comparisonTail(
  tag: string,
  kind: TemplateMarkerKind | undefined,
  path: string
): string | undefined {
  if (kind !== 'if' && kind !== 'unless') return undefined;
  // `dx:` and the kind, then `:`, then the path.
  const start = 3 + kind.length + 1 + path.length;
  return tag.length > start ? tag.slice(start) : undefined;
}

/**
 * The outline of a marker collection: its markers and its invalid controls, merged in document
 * order. Parents come before their children in the collection.
 */
export function templateOutline(
  pkg: OoxmlPackage,
  collection: Pick<TemplateMarkerCollection, 'markers' | 'invalidControls'>
): readonly TemplateOutlineEntry[] {
  const { markers, invalidControls } = collection;
  // Per marker index: the list paths above and inside it, and its nearest enclosing list.
  const listPaths: (readonly TemplateDataPath[])[] = [];
  const parentLists: (number | null)[] = [];
  // Per marker index: its position in the outline.
  const outlineIndex: number[] = [];
  const entries: TemplateOutlineEntry[] = [];
  const at = (markerIndex: number | null) =>
    markerIndex === null ? null : (outlineIndex[markerIndex] ?? null);
  const scopeOf = (parent: number | null) => (parent === null ? [] : listPaths[parent]!);
  const parentListOf = (parent: number | null): number | null => {
    if (parent === null) return null;
    const parentMarker = markers[parent];
    return parentMarker?.form === 'control' && parentMarker.kind === 'list'
      ? parent
      : parentLists[parent]!;
  };

  let invalidAt = 0;
  const addInvalidBefore = (before: number): void => {
    for (; invalidAt < invalidControls.length; invalidAt += 1) {
      const control = invalidControls[invalidAt]!;
      if (control.before > before) return;
      const part = pkg.parts.get(control.partName);
      entries.push(
        Object.freeze({
          index: entries.length,
          form: 'control',
          kind: 'invalid',
          problem: control.code,
          ...(control.kind ? { taggedKind: control.kind } : {}),
          path: control.path,
          ...optional('comparison', comparisonTail(control.tag, control.kind, control.path)),
          level: control.level,
          story: control.story,
          partName: control.partName,
          scope: joinListScope(scopeOf(control.parent)),
          parent: at(control.parent),
          parentList: at(parentListOf(control.parent)),
          nodeId: control.node.id,
          tag: control.tag,
          selection: part ? controlSelection(part, control.node) : null,
        })
      );
    }
  };

  for (const marker of markers) {
    addInvalidBefore(marker.index);
    const parent = marker.parent;
    const enclosing = scopeOf(parent);
    const parentList = parentListOf(parent);
    const isList = marker.form === 'control' && marker.kind === 'list';
    listPaths.push(isList ? [...enclosing, marker.path] : enclosing);
    parentLists.push(parentList);
    outlineIndex.push(entries.length);
    entries.push(
      Object.freeze({
        index: entries.length,
        form: marker.form,
        kind: marker.kind,
        path: marker.path.text,
        ...(marker.form === 'control'
          ? optional('comparison', comparisonTail(marker.tag, marker.kind, marker.path.text))
          : {}),
        level: marker.form === 'control' ? marker.level : 'inline',
        story: marker.story,
        partName: marker.partName,
        scope: joinListScope(enclosing),
        parent: at(parent),
        parentList: at(parentList),
        nodeId: marker.form === 'control' ? marker.node.id : marker.paragraph.id,
        ...(marker.form === 'control' ? { tag: marker.tag } : {}),
        selection: markerSelection(pkg, marker),
      })
    );
  }
  addInvalidBefore(Number.POSITIVE_INFINITY);
  return Object.freeze(entries);
}
