// The rows that a table resize op reads and writes, including rows that a content control wraps.

import { flattenContentControls } from '../package/content-control-nodes.ts';
import type { OoxmlElement, OoxmlTableCellNode, OoxmlTableRowNode } from '../package/ooxml-tree.ts';
import type { TableTopologyLimits } from './table-constraints.ts';
import { isWmlElement } from './tree-op-table-shared.ts';
import { readEditableTableTopology, type EditableTableTopology } from './tree-op-table-topology.ts';
import type { TreeOpRejection } from './tree-op-types.ts';

export type TableResizeTopologyResult =
  | { readonly ok: true; readonly topology: EditableTableTopology }
  | { readonly ok: false; readonly reason: TreeOpRejection };

function hasDuplicateProperty(
  node: OoxmlTableRowNode | OoxmlTableCellNode,
  localName: string
): boolean {
  let count = 0;
  for (const child of node.children) {
    if (isWmlElement(child, localName)) count += 1;
  }
  return count > 1;
}

/**
 * `topology` with every row of the table, in document order, also the rows inside a row-level
 * content control (`CT_SdtRow`) and the cells inside a cell-level one (`CT_SdtCell`).
 *
 * The editable topology holds only the direct `w:tr` children of `w:tbl`, because row insertion
 * and removal work on that list. A resize changes only properties: `w:trHeight` of one row, or
 * `w:tcW` of the cells over the resized grid columns. The layout unwraps the controls and lays
 * the wrapped rows on the same grid, so a column resize that skipped them left the header and
 * the body with different widths. Each edit replaces a node by id, so the controls stay as they
 * were.
 */
export function tableResizeTopology(topology: EditableTableTopology): TableResizeTopologyResult {
  const flat = flattenContentControls(topology.table.children);
  if (flat === topology.table.children) return { ok: true, topology };
  const direct = new Map(topology.rows.map((entry) => [entry.row.id, entry]));
  const rows: { row: OoxmlTableRowNode; cells: readonly OoxmlTableCellNode[] }[] = [];
  for (const child of flat) {
    if (child.kind !== 'tableRow') continue;
    const known = direct.get(child.id);
    if (known) {
      rows.push(known);
      continue;
    }
    if (hasDuplicateProperty(child, 'trPr')) {
      return { ok: false, reason: 'duplicate-property-container' };
    }
    const cells: OoxmlTableCellNode[] = [];
    for (const cell of flattenContentControls(child.children)) {
      if (cell.kind !== 'tableCell') continue;
      if (hasDuplicateProperty(cell, 'tcPr')) {
        return { ok: false, reason: 'duplicate-property-container' };
      }
      cells.push(cell);
    }
    rows.push({ row: child, cells });
  }
  return { ok: true, topology: { ...topology, rows } };
}

/** Read the topology of table `tableId` for a resize op: {@link tableResizeTopology} of it. */
export function readTableResizeTopology(
  root: OoxmlElement,
  tableId: string,
  limits?: TableTopologyLimits
): TableResizeTopologyResult {
  const result = readEditableTableTopology(root, tableId, limits);
  if (!result.ok) {
    return {
      ok: false,
      reason: result.reason === 'duplicate-node-id' ? 'unknown-table' : result.reason,
    };
  }
  return tableResizeTopology(result.topology);
}
