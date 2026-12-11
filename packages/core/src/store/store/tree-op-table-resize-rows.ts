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

function hasDuplicateProperty(node: OoxmlTableCellNode, localName: string): boolean {
  let count = 0;
  for (const child of node.children) {
    if (isWmlElement(child, localName)) count += 1;
  }
  return count > 1;
}

/**
 * `topology` with the cells inside a cell-level content control (`CT_SdtCell`) too.
 *
 * The editable topology already holds every row, also the rows inside a row-level control
 * (`CT_SdtRow`), but only the direct `w:tc` children of each row, because column insertion and
 * removal work on that list. A resize changes only properties: `w:trHeight` of one row, or
 * `w:tcW` of the cells over the resized grid columns. The layout unwraps the controls and lays
 * the wrapped cells on the same grid, so a column resize that skipped them left the rows with
 * different widths. Each edit replaces a node by id, so the controls stay as they were.
 */
export function tableResizeTopology(topology: EditableTableTopology): TableResizeTopologyResult {
  let wrapped = false;
  const rows: { row: OoxmlTableRowNode; cells: readonly OoxmlTableCellNode[] }[] = [];
  for (const entry of topology.rows) {
    const flat = flattenContentControls(entry.row.children);
    if (flat === entry.row.children) {
      rows.push(entry);
      continue;
    }
    wrapped = true;
    const cells: OoxmlTableCellNode[] = [];
    for (const cell of flat) {
      if (cell.kind !== 'tableCell') continue;
      if (hasDuplicateProperty(cell, 'tcPr')) {
        return { ok: false, reason: 'duplicate-property-container' };
      }
      cells.push(cell);
    }
    rows.push({ row: entry.row, cells });
  }
  return { ok: true, topology: wrapped ? { ...topology, rows } : topology };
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
