// Content that a repeating section clone cannot copy safely (`template-report-generation` §1.6).
//
// A clone copies an item as it is. Three kinds of content would make the copy wrong:
//
// - a footnote or endnote reference: the copy would point at the same note, and a note has one
//   reference;
// - a comment range or reference: the copy would duplicate an anchor of the same comment;
// - a `w:vMerge` that continues across the item edge: the copy would split or extend a merge
//   that belongs to rows outside the item.
//
// Each refuses the clone with `unsupported`, before anything changes.

import { flattenContentControls } from '../package/content-control-nodes.ts';
import { parentNodeOf } from '../package/ooxml-edit.ts';
import { WML_NAMESPACE_URI } from '../package/ooxml-shared.ts';
import type { OoxmlElement, OoxmlNode, OoxmlPart } from '../package/ooxml-tree.ts';
import type { TreeOpRejection } from './tree-op-types.ts';

const REFUSED_ELEMENTS: ReadonlySet<string> = new Set([
  'footnoteReference',
  'endnoteReference',
  'commentRangeStart',
  'commentRangeEnd',
  'commentReference',
]);

function isWml(node: OoxmlNode, localName: string): node is OoxmlElement {
  return (
    node.kind !== 'textValue' &&
    node.namespaceUri === WML_NAMESPACE_URI &&
    node.localName === localName
  );
}

function wmlChild(node: OoxmlElement, localName: string): OoxmlElement | undefined {
  for (const child of node.children) if (isWml(child, localName)) return child;
  return undefined;
}

function wmlVal(node: OoxmlElement | undefined): string | undefined {
  return node?.attributes.find(
    (attribute) => attribute.localName === 'val' && attribute.namespaceUri === WML_NAMESPACE_URI
  )?.value;
}

/** A positive grid count from `@w:val`, or `fallback`. Used only to compare columns. */
function gridCount(node: OoxmlElement | undefined, fallback: number): number {
  const raw = wmlVal(node);
  if (raw === undefined || !/^\d{1,5}$/.test(raw)) return fallback;
  return Number(raw);
}

/** Whether the subtree holds a note reference or a comment anchor. Iterative. */
function holdsRefusedElement(root: OoxmlNode): boolean {
  const stack: OoxmlNode[] = [root];
  for (let node = stack.pop(); node; node = stack.pop()) {
    if (node.kind === 'textValue') continue;
    if (node.namespaceUri === WML_NAMESPACE_URI && REFUSED_ELEMENTS.has(node.localName)) {
      return true;
    }
    for (const child of node.children) stack.push(child);
  }
  return false;
}

const isRow = (node: OoxmlNode): boolean => node.kind === 'tableRow' || isWml(node, 'tr');
const isCell = (node: OoxmlNode): boolean => node.kind === 'tableCell' || isWml(node, 'tc');

/** The grid columns of a row's vertically merged cells, and which of them continue a merge. */
function verticalMerges(row: OoxmlElement): {
  readonly merged: ReadonlySet<number>;
  readonly continued: ReadonlySet<number>;
} {
  const merged = new Set<number>();
  const continued = new Set<number>();
  const trPr = wmlChild(row, 'trPr');
  let column = gridCount(trPr && wmlChild(trPr, 'gridBefore'), 0);
  for (const cell of flattenContentControls(row.children)) {
    if (cell.kind === 'textValue' || !isCell(cell)) continue;
    const tcPr = wmlChild(cell, 'tcPr');
    const span = Math.max(1, gridCount(tcPr && wmlChild(tcPr, 'gridSpan'), 1));
    const vMerge = tcPr && wmlChild(tcPr, 'vMerge');
    if (vMerge) {
      const value = wmlVal(vMerge);
      for (let offset = 0; offset < span; offset += 1) {
        merged.add(column + offset);
        if (value === undefined || value === 'continue') continued.add(column + offset);
      }
    }
    column += span;
  }
  return { merged, continued };
}

/** The table rows of a node, with row-level controls flattened away. */
function rowsOf(node: OoxmlElement): OoxmlElement[] {
  const children: OoxmlNode[] = [];
  for (const child of node.children) {
    if (child.kind === 'contentControlContent' || isWml(child, 'sdtContent')) {
      children.push(...child.children);
    } else {
      children.push(child);
    }
  }
  return flattenContentControls(children).filter(
    (child): child is OoxmlElement => child.kind !== 'textValue' && isRow(child)
  );
}

const isTable = (node: OoxmlNode): boolean => node.kind === 'table' || isWml(node, 'tbl');

/** A row-level content control or its content element: what sits between a table and a row. */
const isRowWrapper = (node: OoxmlNode): boolean =>
  node.kind === 'contentControl' ||
  node.kind === 'contentControlContent' ||
  isWml(node, 'sdt') ||
  isWml(node, 'sdtContent');

/** The deepest wrapper nesting the row search follows, as `flattenContentControls` does. */
const MAX_WRAPPER_DEPTH = 64;

/** The first row in `node`: the node itself, or the first row inside its wrappers. */
function firstRowIn(node: OoxmlNode, depth = 0): OoxmlElement | null {
  if (node.kind === 'textValue') return null;
  if (isRow(node)) return node;
  if (!isRowWrapper(node) || depth >= MAX_WRAPPER_DEPTH) return null;
  for (const child of node.children) {
    const row = firstRowIn(child, depth + 1);
    if (row) return row;
  }
  return null;
}

/**
 * The row that follows `row` in its table, through any row-level controls, or null.
 *
 * It climbs from the row to the table and reads only the siblings after each step. Reading
 * every row of the table made each expansion of a report list cost the table length.
 */
function nextRowAfter(part: OoxmlPart, row: OoxmlNode): OoxmlElement | null {
  let current = row;
  for (let depth = 0; depth <= MAX_WRAPPER_DEPTH; depth += 1) {
    const parent = parentNodeOf(part, current.id);
    if (!parent) return null;
    const siblings = parent.children;
    let at = siblings.findIndex((child) => child.id === current.id);
    for (at += 1; at > 0 && at < siblings.length; at += 1) {
      const next = firstRowIn(siblings[at]!);
      if (next) return next;
    }
    if (isTable(parent) || !isRowWrapper(parent)) return null;
    current = parent;
  }
  return null;
}

/**
 * The first grid column (0-based) where a `w:vMerge` crosses the edge of the rows from `first` to
 * `last`: a merge that `first` continues from the row above, or one that `last` takes part in and
 * the row below continues. Null when every merge stays inside or outside the rows.
 *
 * Shared by the repeating section clone and the row wrap (`report-template-designer` §1.2), so a
 * wrap and a fill refuse the same tables.
 */
export function verticalMergeCrossingColumn(
  part: OoxmlPart,
  first: OoxmlElement,
  last: OoxmlElement
): number | null {
  const fromAbove = smallest(verticalMerges(first).continued, () => true);
  if (fromAbove !== null) return fromAbove;
  const next = nextRowAfter(part, last);
  if (!next) return null;
  const { merged } = verticalMerges(last);
  return smallest(verticalMerges(next).continued, (column) => merged.has(column));
}

/** The smallest column that passes `keep`, or null. A loop: no varargs spread in the store. */
function smallest(columns: ReadonlySet<number>, keep: (column: number) => boolean): number | null {
  let found: number | null = null;
  for (const column of columns) {
    if (keep(column) && (found === null || column < found)) found = column;
  }
  return found;
}

/** Whether a merge in a row-level item continues from a row above it or into a row below. */
function crossesVerticalMerge(part: OoxmlPart, item: OoxmlElement): boolean {
  const rows = rowsOf(item);
  if (rows.length === 0) return false;
  return verticalMergeCrossingColumn(part, rows[0]!, rows[rows.length - 1]!) !== null;
}

/** `unsupported` when `item` holds content a clone cannot copy safely, else null. */
export function itemCloneRefusal(part: OoxmlPart, item: OoxmlElement): TreeOpRejection | null {
  if (holdsRefusedElement(item)) return 'unsupported';
  if (crossesVerticalMerge(part, item)) return 'unsupported';
  return null;
}
