// The content that a list prototype cannot hold (`report-template-model`, rule
// `unsupported-prototype-content`): a note reference or a comment, because a copy of the
// prototype would need a new note or comment.
//
// One walk reads the content of the outermost lists with a stack of the open lists
// (`report-designer-priorities` design D1). An element found in the walk counts for every open
// list, so nested lists do not read their content again for each level of nesting. Each list
// sees its content to the same depth as a walk of its prototype alone, so the result is the
// first such element of each prototype, in document order, as before.
//
// The walk from each outer list is cached by the list control object, so an edit outside a
// list does not read the list again.
//
// The template is attacker-controlled. The walk uses an explicit stack, and it goes deeper only
// while some open list is within `MAX_PROTOTYPE_DEPTH` of its own prototype.

import { WML_NAMESPACE_URI } from '../store/package/ooxml-shared.ts';
import type { OoxmlContentControlNode, OoxmlNode } from '../store/package/ooxml-tree.ts';
import type { TemplateControlMarker, TemplateMarker } from './template-markers.ts';

/** The deepest element nesting below a prototype node that the walk reads for that list. */
const MAX_PROTOTYPE_DEPTH = 256;

/** Elements a list prototype cannot hold, because a copy would need a new note or comment. */
const UNSUPPORTED_PROTOTYPE_ELEMENTS: ReadonlySet<string> = new Set([
  'footnoteReference',
  'endnoteReference',
  'commentRangeStart',
  'commentRangeEnd',
  'commentReference',
]);

/** A list whose prototype the walk is in, and the depth of the prototype node it entered at. */
interface OpenList {
  readonly list: OoxmlContentControlNode;
  readonly base: number;
}

type Step =
  | { readonly enter: true; readonly node: OoxmlNode; readonly depth: number }
  | { readonly enter: false; readonly opened: number };

/** The walk from one list: the lists it entered, and the first element found for each. */
interface ListWalk {
  readonly entered: ReadonlySet<OoxmlContentControlNode>;
  readonly found: ReadonlyMap<OoxmlContentControlNode, string>;
}

/**
 * The walk from each list control object. The result of a list depends only on its own
 * content, which the store keeps by identity when an edit does not change it. A list that the
 * cached walk did not enter, because it was no marker then, walks alone, so a cached walk is
 * never wrong for it.
 */
const listWalks = new WeakMap<OoxmlContentControlNode, ListWalk>();

/** Counts the list walks, so tests can check that the cache skips unchanged lists. */
export const templatePrototypeWalks = { lists: 0 };

/** Walk the prototype of `start`, and the lists that open inside it. */
function walkFrom(
  start: TemplateControlMarker,
  listsAt: ReadonlyMap<OoxmlNode, readonly OoxmlContentControlNode[]>
): ListWalk {
  templatePrototypeWalks.lists += 1;
  const entered = new Set<OoxmlContentControlNode>();
  const found = new Map<OoxmlContentControlNode, string>();
  const open: OpenList[] = [];
  const steps: Step[] = [];
  const roots = start.prototype!.nodes;
  for (let index = roots.length - 1; index >= 0; index -= 1) {
    steps.push({ enter: true, node: roots[index]!, depth: 0 });
  }
  for (let step = steps.pop(); step; step = steps.pop()) {
    if (!step.enter) {
      open.length -= step.opened;
      continue;
    }
    const { node, depth } = step;
    if (node.kind === 'textValue') continue;

    const starting = listsAt.get(node);
    if (starting) {
      for (const list of starting) {
        entered.add(list);
        open.push({ list, base: depth });
      }
    }
    // The open lists that read this node: those within their depth bound.
    let deepest = -1;
    for (const entry of open) {
      if (depth - entry.base <= MAX_PROTOTYPE_DEPTH) {
        deepest = Math.max(deepest, MAX_PROTOTYPE_DEPTH - (depth - entry.base));
      }
    }
    if (
      node.namespaceUri === WML_NAMESPACE_URI &&
      UNSUPPORTED_PROTOTYPE_ELEMENTS.has(node.localName)
    ) {
      for (const entry of open) {
        if (depth - entry.base <= MAX_PROTOTYPE_DEPTH && !found.has(entry.list)) {
          found.set(entry.list, node.localName);
        }
      }
    }
    if (starting) steps.push({ enter: false, opened: starting.length });
    // Children sit one level deeper: read them only while some open list still reaches them.
    if (deepest > 0) {
      for (let index = node.children.length - 1; index >= 0; index -= 1) {
        steps.push({ enter: true, node: node.children[index]!, depth: depth + 1 });
      }
    }
  }
  return { entered, found };
}

/**
 * The first unsupported element of each list prototype, by its local name, such as
 * `footnoteReference`. A list whose prototype holds none is not in the map.
 */
export function unsupportedPrototypeContent(
  markers: readonly TemplateMarker[]
): ReadonlyMap<TemplateControlMarker, string> {
  const result = new Map<TemplateControlMarker, string>();
  const lists: TemplateControlMarker[] = [];
  /** The lists whose prototype starts at a node. */
  const listsAt = new Map<OoxmlNode, OoxmlContentControlNode[]>();
  for (const marker of markers) {
    if (marker.form !== 'control' || marker.kind !== 'list' || !marker.prototype) continue;
    lists.push(marker);
    for (const node of marker.prototype.nodes) {
      const at = listsAt.get(node);
      if (at) at.push(marker.node);
      else listsAt.set(node, [marker.node]);
    }
  }

  // Lists come in document order, so an outer list enters its inner lists. A list that no
  // walk entered, because it is deeper than the bound of every open list, walks alone.
  const walks: ListWalk[] = [];
  const walkOf = (list: OoxmlContentControlNode): ListWalk | undefined => {
    for (let index = walks.length - 1; index >= 0; index -= 1) {
      if (walks[index]!.entered.has(list)) return walks[index];
    }
    return undefined;
  };
  for (const marker of lists) {
    let walk = walkOf(marker.node);
    if (!walk) {
      const cached = listWalks.get(marker.node);
      walk = cached?.entered.has(marker.node) ? cached : walkFrom(marker, listsAt);
      listWalks.set(marker.node, walk);
      walks.push(walk);
    }
    const name = walk.found.get(marker.node);
    if (name !== undefined) result.set(marker, name);
  }
  return result;
}
