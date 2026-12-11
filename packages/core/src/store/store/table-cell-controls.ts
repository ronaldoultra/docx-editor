// The content controls that sit inside the cells of one table.
//
// A row or column change, a merge, or a split rearranges the rows and the cells of a table. A
// control that wraps rows or cells has that structure as its content, so the change edits it. A
// control inside a cell keeps every character it holds: the change only moves it, or removes it
// with its row or column, and a removal is asked as a removal. So a `contentLocked` field in a
// cell does not stop a row delete, as in Word.

import { contentControlsIn } from '../package/content-control-nodes.ts';
import type { OoxmlNode } from '../package/ooxml-tree.ts';

/** The deepest structure walk between a table and its cells. A deeper file is walked no further. */
const MAX_STRUCTURE_DEPTH = 64;

/** The ids of the controls inside the cells of `table`, nested tables included. */
export function cellContentControlIds(table: OoxmlNode): ReadonlySet<string> {
  const ids = new Set<string>();
  const walk = (node: OoxmlNode, depth: number): void => {
    if (node.kind === 'textValue' || depth > MAX_STRUCTURE_DEPTH) return;
    for (const child of node.children) {
      if (child.kind === 'tableCell') {
        for (const entry of contentControlsIn(child)) ids.add(entry.node.id);
      } else {
        walk(child, depth + 1);
      }
    }
  };
  walk(table, 0);
  return ids;
}
