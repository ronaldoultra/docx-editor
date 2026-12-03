// Wrapping existing blocks in a NEW content control (store lane).
//
// The report designer marks a list, a condition, or a group by putting a control AROUND content
// that is already there. Building that control from `deleteBlock` and `insertBlocks` would give
// the content fresh node ids, and the selection, the comment anchors, and the collaboration
// addresses of that content would break. This op moves the same nodes into the control, so every
// id under it stays.
//
// `report-template-designer` D1. The row-level twin, `wrapRowsInContentControl`, has different
// addresses and refusals, so it is a separate op.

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
