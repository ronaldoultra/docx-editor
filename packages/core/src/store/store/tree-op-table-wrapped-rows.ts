// The rows of a table that a row-level content control (`CT_SdtRow`) wraps, for the structural
// table ops.
//
// A report template keeps its list rows in a `dx:list` control around `w:tr`, and Word keeps the
// rows of a repeating section the same way. Layout unwraps the controls and lays the wrapped rows
// on the same grid, so the editable topology lists them too, in document order. The ops that
// write rows then need three things this module gives: the parent that holds a row, the node to
// remove with a row, and a rebuild of the table that reaches the rows inside the controls.
//
// The unwrap rule and its depth bound are those of `flattenContentControls`, so a row that the
// topology lists is a row that these helpers reach.

import {
  contentControlContentChildren,
  flattenContentControls,
  isContentControlWrapper,
  MAX_CONTENT_CONTROL_NESTING,
} from '../package/content-control-nodes.ts';
import type { OoxmlElement, OoxmlNode } from '../package/ooxml-tree.ts';

/** The table's rows and other children in document order, with row-level controls unwrapped. */
export function tableRowLevelNodes(table: OoxmlElement): readonly OoxmlNode[] {
  return flattenContentControls(table.children);
}

/** True for a control's content element, typed or demoted. */
function isControlContent(node: OoxmlNode): node is OoxmlElement {
  return (
    node.kind !== 'textValue' &&
    (node.kind === 'contentControlContent' || node.localName === 'sdtContent')
  );
}

/**
 * The nodes from the table down to `rowId`: the controls that wrap the row, then the row. Empty
 * when the row is not a row of the table.
 */
function pathToRow(table: OoxmlElement, rowId: string): OoxmlElement[] {
  const search = (nodes: readonly OoxmlNode[], depth: number): OoxmlElement[] | null => {
    for (const node of nodes) {
      if (node.kind === 'textValue') continue;
      if (node.id === rowId) return node.kind === 'tableRow' ? [node] : null;
      if (!isContentControlWrapper(node) || depth >= MAX_CONTENT_CONTROL_NESTING) continue;
      const found = search(contentControlContentChildren(node), depth + 1);
      if (found) return [node, ...found];
    }
    return null;
  };
  return search(table.children, 0) ?? [];
}

/** The node that holds row `rowId` (the table or a control's content), and the row's index. */
export function rowSlotIn(
  table: OoxmlElement,
  rowId: string
): { readonly parentId: string; readonly index: number } | null {
  const path = pathToRow(table, rowId);
  if (path.length === 0) return null;
  const wrapper = path.at(-2);
  const content = wrapper ? wrapper.children.find((child) => isControlContent(child)) : table;
  if (!content || content.kind === 'textValue') return null;
  const parent: OoxmlElement = content;
  const index = parent.children.findIndex((child) => child.id === rowId);
  return index === -1 ? null : { parentId: parent.id, index };
}

/**
 * The node to remove with row `rowId`: the outermost control that holds no other row, or the row.
 * A row-level control with no row left is not a row of the table, and Word drops it with its last
 * row, so the control goes with the row.
 */
export function rowRemovalTargetIn(table: OoxmlElement, rowId: string): string {
  const path = pathToRow(table, rowId);
  let target = rowId;
  for (let at = path.length - 2; at >= 0; at -= 1) {
    const rows = flattenContentControls(contentControlContentChildren(path[at]!)).filter(
      (node) => node.kind === 'tableRow'
    );
    if (rows.length !== 1) break;
    target = path[at]!.id;
  }
  return target;
}

/**
 * The table with each node that `replace` answers for replaced by the nodes it returns, at the
 * top level and inside the row-level controls. A node it does not answer for stays, and a control
 * whose content did not change keeps its identity.
 */
export function rebuildTableRows(
  table: OoxmlElement,
  replace: (node: OoxmlNode) => readonly OoxmlNode[] | undefined
): OoxmlElement {
  const rebuild = (nodes: readonly OoxmlNode[], depth: number): readonly OoxmlNode[] => {
    let changed = false;
    const next: OoxmlNode[] = [];
    for (const node of nodes) {
      const replaced = replace(node);
      if (replaced) {
        changed = true;
        for (const fresh of replaced) next.push(fresh);
        continue;
      }
      const control =
        isContentControlWrapper(node) && depth < MAX_CONTENT_CONTROL_NESTING
          ? rebuildControl(node as OoxmlElement, depth)
          : node;
      if (control !== node) changed = true;
      next.push(control);
    }
    return changed ? next : nodes;
  };
  const rebuildControl = (control: OoxmlElement, depth: number): OoxmlElement => {
    const children = control.children.map((child) => {
      if (!isControlContent(child)) return child;
      const content = rebuild(child.children, depth + 1);
      return content === child.children
        ? child
        : (Object.freeze({ ...child, children: content }) as OoxmlElement);
    });
    return children.every((child, at) => child === control.children[at])
      ? control
      : (Object.freeze({ ...control, children }) as OoxmlElement);
  };
  const children = rebuild(table.children, 0);
  return children === table.children
    ? table
    : (Object.freeze({ ...table, children }) as OoxmlElement);
}
