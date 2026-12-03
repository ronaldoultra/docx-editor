// Wrapping existing blocks in a NEW content control (store lane).
//
// The report designer marks a list, a condition, or a group by putting a control AROUND content
// that is already there. Building that control from `deleteBlock` and `insertBlocks` would give
// the content fresh node ids, and the selection, the comment anchors, and the collaboration
// addresses of that content would break. This op moves the same nodes into the control, so every
// id under it stays.
//
// `report-template-designer` D1. The row-level twin, `wrapRowsInContentControl`, has different
// addresses and refusals, so it is a separate op (§1.2).

import {
  contentControlLevelOf,
  lockForbidsEdit,
  type ContentControlLock,
} from '../package/content-control-nodes.ts';
import {
  createNodeIdAllocator,
  findNode,
  replaceChildren,
  type EditOptions,
} from '../package/ooxml-edit.ts';
import type { OoxmlElement, OoxmlNode, OoxmlPart } from '../package/ooxml-tree.ts';
import { controlElement, newControlProperties } from './tree-op-content-control-insert.ts';
import {
  contentControlEffect,
  contentControlLockAt,
  isWritableContentControlMetadata,
} from './tree-op-content-controls.ts';
import { verticalMergeCrossingColumn } from './repeating-section-safety.ts';
import { fromEdit, parentOf } from './tree-op-nodes.ts';
import type { TreeOpRejection, TreeOpResult } from './tree-op-types.ts';
import { CONTENT_CONTROL_LOCKS } from './tree-op-validate-controls.ts';

/**
 * Wrap the consecutive sibling blocks from `firstBlockId` to `lastBlockId` in a new block-level
 * rich text control.
 *
 * A block is a paragraph, a table, or a block-level control. Both ends must have the same parent
 * (a body, a cell, a header or footer, a note, a text box, or a block control's content), and
 * everything between them moves into the control in order: bookmarks and other markers too. The
 * story is the part the transaction runs against, so the op does not name it.
 */
export interface WrapBlocksInContentControlOp {
  readonly op: 'wrapBlocksInContentControl';
  readonly firstBlockId: string;
  /** The same id as `firstBlockId` wraps one block. */
  readonly lastBlockId: string;
  /** The only block type a wrap authors today. Absent means `richText`. */
  readonly type?: 'richText';
  readonly tag?: string;
  /** The title (`w:alias`) that Word shows on the control. */
  readonly alias?: string;
  readonly lock?: ContentControlLock;
}

/** Where the wrapped blocks sit: their parent, and the index span of its children. */
interface BlockRange {
  readonly parent: OoxmlElement;
  readonly start: number;
  readonly end: number;
}

/** Whether `node` is a block a block-level control can hold, addressed by itself. */
function isWrappableBlock(node: OoxmlNode): boolean {
  if (node.kind === 'paragraph' || node.kind === 'table') return true;
  return node.kind === 'contentControl' && contentControlLevelOf(node) === 'block';
}

/** The block range an op names, or why it names none. Shared by validation and the applier. */
function resolveBlockRange(
  part: OoxmlPart,
  op: WrapBlocksInContentControlOp
): BlockRange | TreeOpRejection {
  if (typeof op.firstBlockId !== 'string' || typeof op.lastBlockId !== 'string') {
    return 'invalidArgs';
  }
  const first = findNode(part, op.firstBlockId);
  const last = findNode(part, op.lastBlockId);
  if (!first || !last) return 'unknown-block';
  if (!isWrappableBlock(first) || !isWrappableBlock(last)) return 'not-a-block';
  const parent = parentOf(part, first.id);
  if (!parent) return 'not-a-block';
  // A block control inside a paragraph is impossible, but a file can still nest a paragraph in
  // something that is not a block container. A wrap there would emit a `w:sdt` the schema does
  // not allow, so only the containers whose content is a block sequence pass.
  if (parent.kind === 'paragraph' || parent.kind === 'table' || parent.kind === 'tableRow') {
    return 'not-a-block';
  }
  if (parentOf(part, last.id)?.id !== parent.id) return 'not-adjacent-siblings';
  // Widened: each typed parent kind declares its own child union, and their intersection is empty.
  const siblings: readonly OoxmlNode[] = parent.children;
  const start = siblings.indexOf(first);
  const end = siblings.indexOf(last);
  if (start < 0 || end < 0) return 'tree-invariant';
  if (start > end) return 'invalid-range';
  return { parent, start, end };
}

export function validateWrapBlocksInContentControl(
  part: OoxmlPart,
  op: WrapBlocksInContentControlOp
): TreeOpRejection | null {
  if (op.type !== undefined && op.type !== 'richText') return 'invalidArgs';
  for (const value of [op.tag, op.alias]) {
    if (!isWritableContentControlMetadata(value)) return 'invalid-property-value';
  }
  if (op.lock !== undefined && !CONTENT_CONTROL_LOCKS.has(op.lock)) return 'invalidArgs';
  const range = resolveBlockRange(part, op);
  if (typeof range === 'string') return range;
  // The reach (both ends, by themselves) already asks the controls that enclose the range.
  // Asked again here so the applier, which is reachable on its own, fails closed too.
  if (lockForbidsEdit(contentControlLockAt(part, range.parent.id))) return 'locked';
  return null;
}

export function applyWrapBlocksInContentControl(
  part: OoxmlPart,
  op: WrapBlocksInContentControlOp,
  options?: EditOptions
): TreeOpResult {
  const refusal = validateWrapBlocksInContentControl(part, op);
  if (refusal) return { ok: false, reason: refusal };
  const range = resolveBlockRange(part, op);
  if (typeof range === 'string') return { ok: false, reason: range };

  const { parent, start, end } = range;
  const nextId = createNodeIdAllocator(part);
  const properties = newControlProperties(
    part,
    {
      type: 'richText',
      ...(op.tag === undefined ? {} : { tag: op.tag }),
      ...(op.alias === undefined ? {} : { alias: op.alias }),
      ...(op.lock === undefined ? {} : { lock: op.lock }),
    },
    nextId
  );
  const control = controlElement(properties, parent.children.slice(start, end + 1), nextId);
  const children = [...parent.children.slice(0, start), control, ...parent.children.slice(end + 1)];
  return fromEdit(
    replaceChildren(part, parent.id, children, options),
    contentControlEffect(control.id, 'flow-structural')
  );
}

/**
 * Wrap the consecutive rows from `firstRowId` to `lastRowId` of the table `tableId` in a new
 * row-level rich text control.
 *
 * The rows sit in the table itself or in the content of one row-level control of it. A range may
 * hold a row-level control only whole: an end row that sits in a control must be that control's
 * first row (at the start) or its last row (at the end), so the new control goes around it. A
 * range that cuts a control in two is `invalidArgs`. A `w:vMerge` that crosses the first or the
 * last row is `unsupported`, as for a repeating section clone, and the applier names the grid
 * column in `detail`.
 */
export interface WrapRowsInContentControlOp {
  readonly op: 'wrapRowsInContentControl';
  readonly tableId: string;
  readonly firstRowId: string;
  /** The same id as `firstRowId` wraps one row. */
  readonly lastRowId: string;
  readonly tag?: string;
  /** The title (`w:alias`) that Word shows on the control. */
  readonly alias?: string;
  readonly lock?: ContentControlLock;
}

/** Where the wrapped rows sit: the table or a row control's content, and the index span. */
interface RowRange {
  readonly container: OoxmlElement;
  readonly start: number;
  readonly end: number;
  readonly firstRow: OoxmlElement;
  readonly lastRow: OoxmlElement;
}

/** The deepest row control nesting a row search follows (a control and its content each count). */
const MAX_ROW_WRAPPER_DEPTH = 128;

const isRowWrapper = (node: OoxmlNode): boolean =>
  node.kind === 'contentControl' || node.kind === 'contentControlContent';

/**
 * The ancestors of `row` up to the table `tableId`, nearest first, the table last. Only row
 * controls may sit between them. `unknown-row` when the row is in another table (a nested one),
 * `invalidArgs` when another wrapper (a `w:customXml`) holds it.
 */
function rowAncestry(
  part: OoxmlPart,
  row: OoxmlNode,
  tableId: string
): OoxmlElement[] | TreeOpRejection {
  const ancestors: OoxmlElement[] = [];
  let current: OoxmlNode = row;
  for (let depth = 0; depth <= MAX_ROW_WRAPPER_DEPTH; depth += 1) {
    const parent = parentOf(part, current.id);
    if (!parent) return 'unknown-row';
    ancestors.push(parent);
    if (parent.kind === 'table') return parent.id === tableId ? ancestors : 'unknown-row';
    if (!isRowWrapper(parent)) return 'invalidArgs';
    current = parent;
  }
  return 'invalidArgs';
}

/** The first or the last row inside `node`: the node itself, or one inside its row controls. */
function edgeRowIn(node: OoxmlNode, edge: 'first' | 'last', depth = 0): OoxmlNode | null {
  if (node.kind === 'tableRow') return node;
  if (node.kind === 'textValue' || !isRowWrapper(node) || depth >= MAX_ROW_WRAPPER_DEPTH) {
    return null;
  }
  const count = node.children.length;
  for (let index = 0; index < count; index += 1) {
    const child = node.children[edge === 'first' ? index : count - 1 - index]!;
    const row = edgeRowIn(child, edge, depth + 1);
    if (row) return row;
  }
  return null;
}

/** The row range an op names, or why it names none. Shared by validation and the applier. */
function resolveRowRange(
  part: OoxmlPart,
  op: WrapRowsInContentControlOp
): RowRange | TreeOpRejection {
  if (
    typeof op.tableId !== 'string' ||
    typeof op.firstRowId !== 'string' ||
    typeof op.lastRowId !== 'string'
  ) {
    return 'invalidArgs';
  }
  const table = findNode(part, op.tableId);
  if (!table || table.kind !== 'table') return 'unknown-table';
  const firstRow = findNode(part, op.firstRowId);
  const lastRow = findNode(part, op.lastRowId);
  if (!firstRow || !lastRow || firstRow.kind !== 'tableRow' || lastRow.kind !== 'tableRow') {
    return 'unknown-row';
  }
  const fromFirst = rowAncestry(part, firstRow, op.tableId);
  if (typeof fromFirst === 'string') return fromFirst;
  const fromLast = rowAncestry(part, lastRow, op.tableId);
  if (typeof fromLast === 'string') return fromLast;

  // The deepest container both ends share: the table, or the content of one row control.
  const onLastPath = new Set(fromLast.map((node) => node.id));
  const at = fromFirst.findIndex(
    (node) =>
      onLastPath.has(node.id) && (node.kind === 'table' || node.kind === 'contentControlContent')
  );
  if (at < 0) return 'tree-invariant';
  const container = fromFirst[at]!;
  const lastAt = fromLast.findIndex((node) => node.id === container.id);
  // The child of the container that each end climbs through: the row, or a row control.
  const startItem = at === 0 ? firstRow : fromFirst[at - 1]!;
  const endItem = lastAt === 0 ? lastRow : fromLast[lastAt - 1]!;
  // A range that starts after the first row of a control, or ends before its last row, would
  // cut that control in two: a partial overlap.
  if (edgeRowIn(startItem, 'first') !== firstRow || edgeRowIn(endItem, 'last') !== lastRow) {
    return 'invalidArgs';
  }
  // Widened: each typed parent kind declares its own child union, and their intersection is empty.
  const siblings: readonly OoxmlNode[] = container.children;
  const start = siblings.indexOf(startItem);
  const end = siblings.indexOf(endItem);
  if (start < 0 || end < 0) return 'tree-invariant';
  if (start > end) return 'invalid-range';
  return { container, start, end, firstRow, lastRow };
}

export function validateWrapRowsInContentControl(
  part: OoxmlPart,
  op: WrapRowsInContentControlOp
): TreeOpRejection | null {
  for (const value of [op.tag, op.alias]) {
    if (!isWritableContentControlMetadata(value)) return 'invalid-property-value';
  }
  if (op.lock !== undefined && !CONTENT_CONTROL_LOCKS.has(op.lock)) return 'invalidArgs';
  const range = resolveRowRange(part, op);
  if (typeof range === 'string') return range;
  if (lockForbidsEdit(contentControlLockAt(part, range.container.id))) return 'locked';
  if (verticalMergeCrossingColumn(part, range.firstRow, range.lastRow) !== null) {
    return 'unsupported';
  }
  return null;
}

/**
 * The `detail` of a row wrap refusal: the grid column (counted from 1) where a vertical merge
 * crosses the range edge. Undefined for every other refusal. `applyTreeOp` validates before it
 * dispatches, so it asks here to keep the column on the result.
 */
function wrapRowsRefusalDetail(
  part: OoxmlPart,
  op: WrapRowsInContentControlOp
): string | undefined {
  const range = resolveRowRange(part, op);
  if (typeof range === 'string') return undefined;
  const column = verticalMergeCrossingColumn(part, range.firstRow, range.lastRow);
  if (column === null) return undefined;
  return `a vertical merge crosses the range edge in grid column ${column + 1}`;
}

/** The refusal result for a row wrap, with the merge column when there is one. */
export function rowWrapRefusal(
  part: OoxmlPart,
  op: WrapRowsInContentControlOp,
  reason: TreeOpRejection
): TreeOpResult {
  const detail = reason === 'unsupported' ? wrapRowsRefusalDetail(part, op) : undefined;
  return detail === undefined ? { ok: false, reason } : { ok: false, reason, detail };
}

export function applyWrapRowsInContentControl(
  part: OoxmlPart,
  op: WrapRowsInContentControlOp,
  options?: EditOptions
): TreeOpResult {
  const refusal = validateWrapRowsInContentControl(part, op);
  if (refusal) return rowWrapRefusal(part, op, refusal);
  const range = resolveRowRange(part, op);
  if (typeof range === 'string') return { ok: false, reason: range };

  const { container, start, end } = range;
  const nextId = createNodeIdAllocator(part);
  const properties = newControlProperties(
    part,
    {
      type: 'richText',
      ...(op.tag === undefined ? {} : { tag: op.tag }),
      ...(op.alias === undefined ? {} : { alias: op.alias }),
      ...(op.lock === undefined ? {} : { lock: op.lock }),
    },
    nextId
  );
  const held = container.children.slice(start, end + 1);
  const control = controlElement(properties, held, nextId);
  const children = [
    ...container.children.slice(0, start),
    control,
    ...container.children.slice(end + 1),
  ];
  return fromEdit(
    replaceChildren(part, container.id, children, options),
    contentControlEffect(control.id, 'flow-structural')
  );
}
