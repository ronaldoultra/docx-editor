// The wrap level and the path type check of `wrapTemplateMarker` (`report-template-designer`
// §3.4, design D1 and D3).
//
// A wrap places a `dx:list`, `dx:if`, `dx:unless`, or `dx:image` control around content that
// already exists. The level of the new control follows the selection: text inside one
// paragraph gives an inline control, rows of one table give a row-level control, and other
// blocks give a block-level control. A selection that is part rows and part text outside the
// table has no level, so the designer refuses it before it reaches the store.

import type { SemanticSelection } from '../layout/semantic-interaction.ts';
import { parentNodeOf } from '../store/package/ooxml-edit.ts';
import type { OoxmlPart } from '../store/package/ooxml-tree.ts';
import type { TemplateDesignerRefusalCode } from './template-designer-paths.ts';

/** The level of the control that a wrap creates. */
export type TemplateWrapLevel = 'inline' | 'blocks' | 'rows';

export type TemplateWrapLevelResult =
  | { readonly ok: true; readonly level: TemplateWrapLevel }
  | { readonly ok: false; readonly code: TemplateDesignerRefusalCode; readonly reason: string };

/** The deepest ancestry the walk follows. A deeper tree is refused, not walked. */
const MAX_ANCESTRY = 256;

/** The ids of the tables and the cells that hold a node, innermost first. */
interface TableAncestry {
  readonly tables: readonly string[];
  readonly cell: string | null;
}

function tableAncestry(part: OoxmlPart, nodeId: string): TableAncestry | null {
  const tables: string[] = [];
  let cell: string | null = null;
  let id = nodeId;
  for (let depth = 0; depth <= MAX_ANCESTRY; depth += 1) {
    const parent = parentNodeOf(part, id);
    if (!parent) return { tables, cell };
    if (parent.kind === 'table') tables.push(parent.id);
    if (parent.kind === 'tableCell' && cell === null) cell = parent.id;
    id = parent.id;
  }
  return null;
}

/**
 * The level of the control that a wrap of `selection` creates.
 *
 * - Text inside one paragraph: `inline`.
 * - A caret in a table cell, or ends in different cells of one table: `rows` of the nearest
 *   table that holds both ends.
 * - Ends outside every table, or in one cell: `blocks`.
 * - One end in a table and the other outside it: refused with `invalid-level`.
 */
export function wrapLevelOf(
  part: OoxmlPart,
  selection: SemanticSelection
): TemplateWrapLevelResult {
  const { anchor, head } = selection;
  const samePara = anchor.paragraphId === head.paragraphId;
  if (samePara && anchor.offset !== head.offset) return { ok: true, level: 'inline' };
  const from = tableAncestry(part, anchor.paragraphId);
  const to = samePara ? from : tableAncestry(part, head.paragraphId);
  if (!from || !to) {
    return { ok: false, code: 'invalid-level', reason: 'the selection is nested too deeply' };
  }
  if (from.tables.length === 0 && to.tables.length === 0) return { ok: true, level: 'blocks' };
  if (samePara) return { ok: true, level: 'rows' };
  if (from.cell !== null && from.cell === to.cell) return { ok: true, level: 'blocks' };
  const shared = from.tables.some((table) => to.tables.includes(table));
  if (shared) return { ok: true, level: 'rows' };
  return {
    ok: false,
    code: 'invalid-level',
    reason: 'the selection holds table rows and blocks outside the table',
  };
}

/** The catalog key of a designer key: no `$.` prefix and no `[]` suffix. */
export function catalogKeyOf(key: string): string {
  let rest = key.startsWith('$.') ? key.slice(2) : key;
  if (rest.endsWith('[]')) rest = rest.slice(0, -2);
  return rest;
}
