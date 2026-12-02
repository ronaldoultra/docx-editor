// Structure rules that a fill removal must keep (ISO/IEC 29500-1 §17.4).
//
// A table cell must end with a paragraph, and a table must hold at least one row. Removing a
// condition or an empty list with its content can break either rule, and Word then refuses
// the file. These reads find the two cases, so fill can empty a control in place of removing
// it, and delete a table whose rows all went.

import { parentNodeOf } from '../store/package/ooxml-edit.ts';
import type { OoxmlNode, OoxmlPart } from '../store/package/ooxml-tree.ts';

/** The deepest nesting these reads follow. */
const MAX_DEPTH = 256;

function isBlock(node: OoxmlNode): boolean {
  return node.kind === 'paragraph' || node.kind === 'table' || node.kind === 'contentControl';
}

function isControlPart(node: OoxmlNode): boolean {
  return node.kind === 'contentControl' || node.kind === 'contentControlContent';
}

/**
 * True when the block-level node is the only block of a table cell, alone or through the
 * content controls around it. Removing it would leave the cell with no paragraph.
 */
export function isOnlyBlockOfCell(part: OoxmlPart, nodeId: string): boolean {
  let childId = nodeId;
  let parent = parentNodeOf(part, childId);
  for (let depth = 0; parent && depth < MAX_DEPTH; depth += 1) {
    const others = parent.children.some((child) => child.id !== childId && isBlock(child));
    if (others) return false;
    if (parent.kind === 'tableCell') return true;
    if (!isControlPart(parent)) return false;
    childId = parent.id;
    parent = parentNodeOf(part, childId);
  }
  return false;
}

/** True when a table holds a row, directly or inside row-level content controls. */
function holdsRow(nodes: readonly OoxmlNode[], depth: number): boolean {
  if (depth > MAX_DEPTH) return true;
  for (const node of nodes) {
    if (node.kind === 'tableRow') return true;
    if (node.kind === 'textValue' || !isControlPart(node)) continue;
    if (holdsRow(node.children, depth + 1)) return true;
  }
  return false;
}

/** The ids of the tables with no row left, innermost first. */
export function emptyTableIds(part: OoxmlPart): readonly string[] {
  const ids: string[] = [];
  const walk = (node: OoxmlNode, depth: number): void => {
    if (node.kind === 'textValue' || depth > MAX_DEPTH) return;
    for (const child of node.children) walk(child, depth + 1);
    if (node.kind === 'table' && !holdsRow(node.children, 0)) ids.push(node.id);
  };
  walk(part.root, 0);
  return ids;
}
