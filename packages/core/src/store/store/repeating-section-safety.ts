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

function enclosingTable(part: OoxmlPart, node: OoxmlNode): OoxmlElement | null {
  let current = parentNodeOf(part, node.id);
  while (current) {
    const isTable =
      current.kind === 'table' ||
      (current.namespaceUri === WML_NAMESPACE_URI && current.localName === 'tbl');
    if (isTable) return current;
    current = parentNodeOf(part, current.id);
  }
  return null;
}

/** Whether a merge in a row-level item continues from a row above it or into a row below. */
function crossesVerticalMerge(part: OoxmlPart, item: OoxmlElement): boolean {
  const rows = rowsOf(item);
  if (rows.length === 0) return false;
  if (verticalMerges(rows[0]!).continued.size > 0) return true;
  const table = enclosingTable(part, item);
  if (!table) return false;
  const tableRows = rowsOf(table);
  const last = rows[rows.length - 1]!;
  const next = tableRows[tableRows.indexOf(last) + 1];
  if (!next) return false;
  const { merged } = verticalMerges(last);
  for (const column of verticalMerges(next).continued) if (merged.has(column)) return true;
  return false;
}

/** `unsupported` when `item` holds content a clone cannot copy safely, else null. */
export function itemCloneRefusal(part: OoxmlPart, item: OoxmlElement): TreeOpRejection | null {
  if (holdsRefusedElement(item)) return 'unsupported';
  if (crossesVerticalMerge(part, item)) return 'unsupported';
  return null;
}
