// `insertListTable` of the template designer (`report-template-designer` "Insert a list
// table" and "List table refusals", design D2).
//
// The action turns catalog keys into written marker paths for the scope at the caret, refuses
// what the designer cannot place, builds the table nodes, and lands them with one
// `insertFragment` through the surface's command lane. One commit gives one undo step, and the
// command lane applies the editing mode, the locks, and the collaboration gate as usual.

import type { ExecErrorCode } from '../contracts/types.ts';
import type { SemanticPosition, SemanticSelection } from '../layout/semantic-interaction.ts';
import { findNode, parentNodeOf } from '../store/package/ooxml-edit.ts';
import { indexStyles, stylesPartOf } from '../store/package/ooxml-indexes.ts';
import {
  MAX_INSERT_TABLE_COLUMNS,
  MIN_TABLE_COLUMN_WIDTH_TWIPS,
} from '../store/store/table-constraints.ts';
import { BLOCK_CONTAINERS } from '../store/store/tree-op-insert-table.ts';
import type { TreeDocOp } from '../store/store/tree-op-types.ts';
import { validateTreeOp } from '../store/store/tree-op-validate.ts';
import type { PaginatedSurface } from './paginated-surface-contract.ts';
import { partOfNodeId, storyScopeOfNodeId } from './surface-scope.ts';
import { writtenPathAt, type TemplateDesignerRefusalCode } from './template-designer-paths.ts';
import { listTableNodes, type ListTableColumnNodes } from './template-designer-table.ts';
import { insideInlineControl } from './template-designer-sites.ts';
import { catalogKeyOf } from './template-designer-wrap.ts';

/** One column of a list table: a field of the list item and its header label. */
export interface TemplateListTableColumn {
  /**
   * The catalog key of the field, such as `vendas[].NOTA`, or a root path with `$.`. It must be
   * in the scope of the list item.
   */
  readonly path: string;
  /** The header label. The default is the field name, as the fields pane shows it. */
  readonly label?: string;
}

/** A list table to insert at a collapsed caret. */
export interface TemplateListTableInsert {
  /**
   * The catalog key of the list, such as `vendas` or `dias[].vendas`, or a root path with `$.`.
   * The designer writes it relative to the list scope at the caret.
   */
  readonly list: string;
  /** The columns, in order. One to 63. */
  readonly columns: readonly TemplateListTableColumn[];
  /**
   * A totals row after the row band: a `dx:sum` marker in each named column (a `path` of
   * `columns`), and the label in the first column that has no sum. The default label is
   * `Total`.
   */
  readonly totals?: { readonly columns: readonly string[]; readonly label?: string };
}

/** What the plan reads from the designer, so this module loads no template lane code. */
export interface ListTableNaming {
  /** The marker tag prefix, `dx:`. */
  readonly tagPrefix: string;
  /** The data path grammar of the template lane. */
  isValidPath(path: string): boolean;
  /** The catalog type of a catalog key, or undefined when the catalog has no entry. */
  typeOf(key: string): string | undefined;
  /** The control title of a marker. */
  title(kind: 'list' | 'field' | 'sum', path: string): string;
  /** The field name of a catalog key, as the fields pane shows it. */
  fieldName(key: string): string;
}

export type ListTableRefusal = {
  readonly ok: false;
  readonly code: TemplateDesignerRefusalCode | ExecErrorCode;
  readonly reason: string;
};

export type ListTableResult =
  { readonly ok: true; readonly changed: boolean; readonly path: string } | ListTableRefusal;

interface ListTablePlan {
  readonly ok: true;
  /** The written path of the list. */
  readonly path: string;
  readonly band: { readonly tag: string; readonly title: string };
  readonly columns: readonly ListTableColumnNodes[];
  readonly totals: { readonly label: string } | null;
}

const DEFAULT_TOTALS_LABEL = 'Total';

function refused(
  code: TemplateDesignerRefusalCode | ExecErrorCode,
  reason: string
): ListTableRefusal {
  return { ok: false, code, reason };
}

/** The written paths, tags, and titles of a list table at `scope`, or the refusal. */
export function planListTable(
  insert: TemplateListTableInsert,
  scope: string,
  naming: ListTableNaming
): ListTablePlan | ListTableRefusal {
  const { columns } = insert;
  if (!Array.isArray(columns) || columns.length === 0) {
    return refused('invalidArgs', 'a list table needs at least one column');
  }
  if (columns.length > MAX_INSERT_TABLE_COLUMNS) {
    return refused('invalidArgs', `a list table has at most ${MAX_INSERT_TABLE_COLUMNS} columns`);
  }
  const list = writtenPathAt(insert.list, scope, naming.isValidPath);
  if (!list.ok) return list;
  const listType = naming.typeOf(catalogKeyOf(insert.list));
  if (listType === undefined ? !list.list : listType !== 'list') {
    return refused('not-a-list', `"${insert.list}" is not a list`);
  }

  const itemScope = `${catalogKeyOf(insert.list)}[]`;
  const sums = new Set(insert.totals?.columns ?? []);
  const built: ListTableColumnNodes[] = [];
  for (const column of columns) {
    const field = writtenPathAt(column.path, itemScope, naming.isValidPath);
    if (!field.ok) return field;
    if (field.list || naming.typeOf(catalogKeyOf(column.path)) === 'list') {
      return refused('invalid-level', `the column "${column.path}" is a list, not a field`);
    }
    const name = naming.fieldName(column.path);
    let total: ListTableColumnNodes['total'];
    if (sums.delete(column.path)) {
      if (field.path.startsWith('$.')) {
        return refused('out-of-scope', `the sum column "${column.path}" is not in the list item`);
      }
      const sumPath = `${list.path}.${field.path}`;
      total = {
        tag: `${naming.tagPrefix}sum:${sumPath}`,
        title: naming.title('sum', sumPath),
        placeholder: name,
      };
    }
    built.push({
      label: column.label ?? name,
      field: {
        tag: `${naming.tagPrefix}field:${field.path}`,
        title: naming.title('field', field.path),
        placeholder: name,
      },
      ...(total ? { total } : {}),
    });
  }
  const [stray] = sums;
  if (stray !== undefined) {
    return refused('out-of-scope', `the sum column "${stray}" is not a column of the table`);
  }
  return {
    ok: true,
    path: list.path,
    band: { tag: `${naming.tagPrefix}list:${list.path}`, title: naming.title('list', list.path) },
    columns: built,
    totals: insert.totals ? { label: insert.totals.label ?? DEFAULT_TOTALS_LABEL } : null,
  };
}

/** `TableGrid` when the styles part defines it as a table style, else no style. */
function tableStyleOf(surface: PaginatedSurface): string | null {
  const styles = indexStyles(stylesPartOf(surface.session.currentPackage()));
  return styles.get('TableGrid')?.type === 'table' ? 'TableGrid' : null;
}

/** Even grid widths over the content width of the caret's section. */
function columnWidths(surface: PaginatedSurface, paragraphId: string, count: number): number[] {
  const section = surface.sectionPropertiesAt(paragraphId);
  const content =
    section.pageSize.widthTwips -
    section.margins.leftTwips -
    section.margins.rightTwips -
    section.margins.gutterTwips;
  const width = Math.max(MIN_TABLE_COLUMN_WIDTH_TWIPS, Math.floor(content / count));
  return Array.from({ length: count }, () => width);
}

function storeRefusal(reason: string, detail: string): ListTableRefusal {
  if (reason === 'locked') return refused('locked', detail);
  if (reason === 'bound') return refused('bound', detail);
  return refused('no-table-here', detail);
}

/**
 * `no-table-here` when a list table cannot go at `at`: the paragraph is not in a block container
 * (body, cell, header, footer, block control), or the offset is strictly inside an inline
 * content control. `null` when the site takes a table. Reads only; the store validation of the
 * insert can still refuse.
 */
export function listTableSiteRefusal(
  session: PaginatedSurface['session'],
  at: Pick<SemanticPosition, 'paragraphId' | 'offset'>
): ListTableRefusal | null {
  const part = partOfNodeId(session, at.paragraphId);
  const paragraph = part ? findNode(part, at.paragraphId) : null;
  const parent = part ? parentNodeOf(part, at.paragraphId) : null;
  if (
    !part ||
    paragraph?.kind !== 'paragraph' ||
    !parent ||
    !BLOCK_CONTAINERS.has(parent.localName) ||
    insideInlineControl(paragraph, at.offset)
  ) {
    return refused('no-table-here', 'a table cannot go at the caret');
  }
  return null;
}

/**
 * Insert a planned list table at the collapsed caret of `surface`, and put the caret in the
 * paragraph after the table, where the person goes on typing.
 */
export function landListTable(
  surface: PaginatedSurface,
  selection: SemanticSelection,
  plan: ListTablePlan
): ListTableResult {
  const { head } = selection;
  const session = surface.session;
  const site = listTableSiteRefusal(session, head);
  if (site) return site;
  const part = partOfNodeId(session, head.paragraphId)!;
  const op: TreeDocOp = {
    op: 'insertFragment',
    paragraphId: head.paragraphId,
    offset: head.offset,
    blocks: [
      listTableNodes({
        band: plan.band,
        columns: plan.columns,
        totals: plan.totals,
        widthsTwips: columnWidths(surface, head.paragraphId, plan.columns.length),
        styleId: tableStyleOf(surface),
      }),
    ],
  };
  const rejection = validateTreeOp(part, op);
  if (rejection) return storeRefusal(rejection, `a table cannot go at the caret (${rejection})`);

  const scope = storyScopeOfNodeId(session, head.paragraphId, { kind: 'body' });
  const applied = surface.applyCommandOps(() => [op], scope);
  if (applied.rejected) {
    const reason = String(applied.reason ?? 'the list table was refused');
    return storeRefusal(reason, surface.state().lastRejection ?? reason);
  }

  // The fragment split the caret paragraph: its head keeps the id, then the table, then the
  // tail with the text after the caret.
  const landed = partOfNodeId(session, head.paragraphId);
  const holder = landed ? parentNodeOf(landed, head.paragraphId) : null;
  const at = holder?.children.findIndex((child) => child.id === head.paragraphId) ?? -1;
  const tail = at >= 0 ? holder!.children[at + 2] : undefined;
  if (tail?.kind === 'paragraph') {
    const caret = { paragraphId: tail.id, offset: 0 };
    surface.setSelection({ anchor: caret, head: caret });
  }
  return { ok: true, changed: applied.committed, path: plan.path };
}
