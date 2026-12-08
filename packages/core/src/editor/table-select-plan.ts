// Whole-table selection, and the Backspace deletion of a whole table or of whole rows.
// Selecting plans no ops, so it is allowed while viewing.

import type { EditorCommand } from '@docx-editor.dev/core/contracts/editor';
import {
  coversWholeTable,
  tableContextAt,
  wholeTableCellSelection,
  type CellSelection,
} from '../layout/semantic-cell-selection.ts';
import type { SemanticLayout } from '../layout/semantic-records.ts';
import type { OoxmlPart } from '../store/package/ooxml-tree.ts';
import type { TreeDocOp } from '../store/store/tree-op-types.ts';
import { readEditableTableTopology } from '../store/store/tree-op-table-topology.ts';
import type { SurfaceEditingMode } from './paginated-surface-contract.ts';
import type { TableCommandPlan, TableCommandPlannerInput } from './table-command-plan.ts';

type SelectTableRegion = Extract<EditorCommand, { type: 'selectTableRegion' }>;

export function planSelectTableRegion(
  input: TableCommandPlannerInput,
  command: SelectTableRegion
): TableCommandPlan {
  if (command.region !== 'table') {
    return {
      ok: false,
      code: 'unsupported',
      reason: `selecting a table ${command.region} is not supported yet`,
    };
  }
  const tableId =
    input.cellSelection?.tableId ??
    tableContextAt(input.layout, input.selection.head.paragraphId)?.tableId;
  const cells = tableId === undefined ? null : wholeTableCellSelection(input.layout, tableId);
  if (!cells)
    return { ok: false, code: 'unsupported', reason: 'the selection is not inside a table' };
  return { ok: true, ops: [], selection: { kind: 'selectCells', cells } };
}

/**
 * Backspace on a whole-table selection deletes the table; Delete only empties its cells.
 * Suggesting keeps the tracked strike of the cell text, because deleting a table has no tracked form.
 */
export function wholeTableDeletionPlan(
  layout: SemanticLayout,
  cellSelection: CellSelection | null,
  mode: SurfaceEditingMode
): TableCommandPlan | null {
  if (mode === 'suggest' || !cellSelection || !coversWholeTable(layout, cellSelection)) return null;
  return {
    ok: true,
    ops: [{ op: 'deleteBlock', blockId: cellSelection.tableId }],
    selection: { kind: 'adoptCommittedCaret' },
  };
}

/**
 * Backspace on a cell selection, as in Word: a whole table goes, and whole rows go. A selection
 * that is not whole rows gives null, and Backspace then empties the cells, as Delete does. A
 * report list band is a set of whole rows, so this is how a person deletes a list from a table.
 */
export function cellDeletionPlan(
  layout: SemanticLayout,
  cellSelection: CellSelection | null,
  mode: SurfaceEditingMode,
  session: { part(): OoxmlPart }
): TableCommandPlan | null {
  const whole = wholeTableDeletionPlan(layout, cellSelection, mode);
  if (whole || mode === 'suggest' || !cellSelection) return whole;
  const topo = readEditableTableTopology(session.part().root, cellSelection.tableId);
  if (!topo.ok) return null;
  const selected = new Set(cellSelection.cellIds);
  const rows = topo.topology.rows.filter((entry) =>
    entry.cells.some((cell) => selected.has(cell.id))
  );
  const wholeRows =
    rows.length > 0 && rows.every((entry) => entry.cells.every((cell) => selected.has(cell.id)));
  if (!wholeRows) return null;
  const ops: TreeDocOp[] = rows.map((entry) => ({
    op: 'deleteTableRow',
    tableId: cellSelection.tableId,
    rowId: entry.row.id,
  }));
  return { ok: true, ops, selection: { kind: 'adoptCommittedCaret' } };
}
