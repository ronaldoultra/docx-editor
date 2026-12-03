// `wrapBlocksInContentControl` and `wrapRowsInContentControl` for the mounted editor
// (`report-template-designer` §1.4).
//
// The store ops name the blocks or rows by node id. A host names a RANGE: its target, or the
// live selection when there is none. Each end of the range climbs to the block, or the row,
// that holds it, so a range that starts in a paragraph and ends in a table cell wraps the
// paragraph and the WHOLE table, as Word does. The store still refuses what the op cannot do:
// a range that cuts a row control in two, or a merge across the edge of a row band.

import type { DocTarget, ExecErrorCode } from '../contracts/types.ts';
import type { SemanticSelection } from '../layout/semantic-interaction.ts';
import { contentControlLevelOf } from '../store/package/content-control-nodes.ts';
import { findNode, parentNodeOf } from '../store/package/ooxml-edit.ts';
import type { OoxmlElement, OoxmlNode, OoxmlPart } from '../store/package/ooxml-tree.ts';
import type { TreeDocOp } from '../store/store/tree-op-types.ts';
import { resolveDocTargetSelection } from './doc-target-resolution.ts';
import type { PaginatedSurface } from './paginated-surface-contract.ts';
import { partOfNodeId } from './surface-scope.ts';

/** The editor-facing wrap commands. `target` defaults to the selection, like every command. */
export interface WrapContentControlCommand {
  type: 'wrapBlocksInContentControl' | 'wrapRowsInContentControl';
  target?: DocTarget;
  tag?: string;
  /** Word's `w:alias`: the label a user sees on the control. */
  title?: string;
}

export type WrapResolution =
  | { ok: true; op: TreeDocOp; paragraphId: string }
  | { ok: false; code: ExecErrorCode; reason: string; target?: DocTarget };

/** The deepest nesting the climb follows. A tree deeper than this is refused, not walked. */
const MAX_DEPTH = 256;

export function isWrapContentControlCommand(command: {
  type: string;
}): command is WrapContentControlCommand {
  return (
    command.type === 'wrapBlocksInContentControl' || command.type === 'wrapRowsInContentControl'
  );
}

/** The node and its ancestors, nearest first, up to the part root. Null past `MAX_DEPTH`. */
function ancestry(part: OoxmlPart, nodeId: string): OoxmlElement[] | null {
  const path: OoxmlElement[] = [];
  let id = nodeId;
  for (let depth = 0; depth <= MAX_DEPTH; depth += 1) {
    const parent = parentNodeOf(part, id);
    if (!parent) return path;
    path.push(parent);
    id = parent.id;
  }
  return null;
}

/** Whether a node holds a sequence of blocks: a body, a cell, a story root, a block control. */
function isBlockContainer(node: OoxmlElement, parent: OoxmlElement | undefined): boolean {
  if (node.kind === 'paragraph' || node.kind === 'table' || node.kind === 'tableRow') return false;
  if (node.kind === 'contentControl') return false;
  if (node.kind === 'contentControlContent') {
    return parent !== undefined && contentControlLevelOf(parent) === 'block';
  }
  return true;
}

/** The index in `items` of the first node that `keep` accepts and `other` holds, or -1. */
function sharedIndex(
  items: readonly OoxmlElement[],
  other: ReadonlySet<string>,
  keep: (node: OoxmlElement, at: number) => boolean
): number {
  return items.findIndex((node, at) => other.has(node.id) && keep(node, at));
}

/** The ancestors of both ends, each starting with the paragraph itself. */
function endPaths(
  part: OoxmlPart,
  from: OoxmlNode,
  to: OoxmlNode
): { from: OoxmlElement[]; to: OoxmlElement[] } | null {
  const fromUp = ancestry(part, from.id);
  const toUp = ancestry(part, to.id);
  if (!fromUp || !toUp || from.kind === 'textValue' || to.kind === 'textValue') return null;
  return { from: [from, ...fromUp], to: [to, ...toUp] };
}

/** First and last of two siblings of `container`, in document order. */
function ordered(
  container: OoxmlElement,
  a: OoxmlElement,
  b: OoxmlElement
): readonly [OoxmlElement, OoxmlElement] {
  const siblings: readonly OoxmlNode[] = container.children;
  return siblings.indexOf(a) <= siblings.indexOf(b) ? [a, b] : [b, a];
}

/** The two blocks a range covers: the children of the deepest container both ends share. */
function blockOp(
  paths: { from: OoxmlElement[]; to: OoxmlElement[] },
  command: WrapContentControlCommand
): TreeDocOp | null {
  const onTo = new Set(paths.to.map((node) => node.id));
  const at = sharedIndex(paths.from, onTo, (node, index) =>
    index > 0 ? isBlockContainer(node, paths.from[index + 1]) : false
  );
  if (at < 1) return null;
  const container = paths.from[at]!;
  const toAt = paths.to.findIndex((node) => node.id === container.id);
  const [first, last] = ordered(container, paths.from[at - 1]!, paths.to[toAt - 1]!);
  return {
    op: 'wrapBlocksInContentControl',
    firstBlockId: first.id,
    lastBlockId: last.id,
    ...metadata(command),
  };
}

/** The row of `path` directly in `table` or in its row controls: the one nearest the table. */
function rowBelow(path: readonly OoxmlElement[], tableAt: number): OoxmlElement | null {
  for (let index = tableAt - 1; index >= 0; index -= 1) {
    if (path[index]!.kind === 'tableRow') return path[index]!;
  }
  return null;
}

/** Whether `a` comes before `b` among the rows of `table`, through its row controls. */
function rowComesFirst(table: OoxmlElement, a: OoxmlElement, b: OoxmlElement): boolean {
  const stack: OoxmlNode[] = [...table.children].reverse();
  for (let node = stack.pop(); node; node = stack.pop()) {
    if (node.id === a.id) return true;
    if (node.id === b.id) return false;
    if (node.kind === 'contentControl' || node.kind === 'contentControlContent') {
      for (let index = node.children.length - 1; index >= 0; index -= 1) {
        stack.push(node.children[index]!);
      }
    }
  }
  return true;
}

/** The rows a range covers: one row per end, in the nearest table that holds both ends. */
function rowOp(
  paths: { from: OoxmlElement[]; to: OoxmlElement[] },
  command: WrapContentControlCommand
): TreeDocOp | null {
  const onTo = new Set(paths.to.map((node) => node.id));
  const at = sharedIndex(paths.from, onTo, (node) => node.kind === 'table');
  if (at < 0) return null;
  const table = paths.from[at]!;
  const toAt = paths.to.findIndex((node) => node.id === table.id);
  const a = rowBelow(paths.from, at);
  const b = rowBelow(paths.to, toAt);
  if (!a || !b) return null;
  const [first, last] = rowComesFirst(table, a, b) ? [a, b] : [b, a];
  return {
    op: 'wrapRowsInContentControl',
    tableId: table.id,
    firstRowId: first.id,
    lastRowId: last.id,
    ...metadata(command),
  };
}

function metadata(command: WrapContentControlCommand): { tag?: string; alias?: string } {
  return {
    ...(command.tag === undefined ? {} : { tag: command.tag }),
    ...(command.title === undefined ? {} : { alias: command.title }),
  };
}

/**
 * The store op a wrap would commit, or the refusal that explains why there is none.
 *
 * Shared by `can` and `exec`, so the probe cannot disagree with the write.
 */
export function resolveContentControlWrap(
  surface: PaginatedSurface,
  command: WrapContentControlCommand
): WrapResolution {
  const withTarget = command.target === undefined ? {} : { target: command.target };
  let selection: SemanticSelection;
  if (command.target === undefined) {
    selection = surface.state().selection;
  } else {
    const resolved = resolveDocTargetSelection(surface, command.target);
    if (!resolved.ok)
      return { ok: false, code: resolved.code, reason: resolved.reason, ...withTarget };
    selection = resolved.selection;
  }
  const fromId = selection.anchor.paragraphId;
  const toId = selection.head.paragraphId;
  const part = partOfNodeId(surface.session, fromId);
  const from = part ? findNode(part, fromId) : null;
  const to = part ? findNode(part, toId) : null;
  if (!part || !from || !to) {
    return {
      ok: false,
      code: 'invalidArgs',
      reason: 'both ends of the range must be in one story',
      ...withTarget,
    };
  }
  const paths = endPaths(part, from, to);
  if (!paths)
    return {
      ok: false,
      code: 'invalidArgs',
      reason: 'the range is nested too deeply',
      ...withTarget,
    };
  const rows = command.type === 'wrapRowsInContentControl';
  const op = rows ? rowOp(paths, command) : blockOp(paths, command);
  if (!op) {
    const reason = rows
      ? 'the range is not inside one table'
      : 'the range has no shared block container';
    return { ok: false, code: 'invalidArgs', reason, ...withTarget };
  }
  return { ok: true, op, paragraphId: fromId };
}
