// The drop check of the template designer (`report-template-designer` "Check a drop position
// for a catalog entry" and "Drop check refusals", `report-designer-field-drag` design D1).
//
// The check reads only: it changes neither the selection nor the document. It runs the same
// checks as the inserts, so a drop and an insert at the same position give the same answer.

import type { EditorPointPosition } from '../contracts/editor-drop.ts';
import type { ExecErrorCode } from '../contracts/types.ts';
import type { SemanticSelection } from '../layout/semantic-interaction.ts';
import { findNode, parentNodeOf } from '../store/package/ooxml-edit.ts';
import type { OoxmlParagraphNode, OoxmlPart } from '../store/package/ooxml-tree.ts';
import { paragraphOffsetIndex } from '../store/store/tree-op-segments.ts';
import { treeLockRefusal } from './content-control-locks.ts';
import type { PaginatedSurface } from './paginated-surface-contract.ts';
import { partOfNodeId, storyScopeOfNodeId } from './surface-scope.ts';
import { listTableSiteRefusal } from './template-designer-list-table.ts';
import { writtenPathAt, type TemplateDesignerRefusalCode } from './template-designer-paths.ts';
import { insideInlineControl } from './template-designer-sites.ts';
import { catalogKeyOf } from './template-designer-wrap.ts';

/** A catalog entry that the person drags: a value field, or a list for a list table. */
export interface TemplateDropEntry {
  /** The catalog key, such as `dias[].vendas[].TOTAL` or `dias[].vendas`. */
  readonly key: string;
  readonly kind: 'field' | 'list';
}

/** The answer of a drop check. A valid check gives the path that the marker writes there. */
export type TemplateDropResult =
  | { readonly ok: true; readonly path: string }
  | {
      readonly ok: false;
      readonly code: TemplateDesignerRefusalCode | ExecErrorCode;
      readonly reason: string;
    };

/** What the drop check reads from the designer. */
export interface TemplateDropContext {
  readonly surface: PaginatedSurface | null;
  /** The list scope at a selection, as `TemplateDesigner.scopeAt` gives it. */
  scopeAt(selection: SemanticSelection): string;
  /** The data path grammar of the template lane. */
  isValidPath(path: string): boolean;
  /** The catalog type of a catalog key, or undefined when the catalog has no entry. */
  typeOf(key: string): string | undefined;
}

/** The deepest walk from a paragraph to its story root. */
const MAX_ANCESTRY = 64;

type Refusal = Extract<TemplateDropResult, { ok: false }>;

function refused(code: Refusal['code'], reason: string): Refusal {
  return { ok: false, code, reason };
}

/** The paragraph at `at` in the active story, or the `notFound` refusal. */
function paragraphAt(
  surface: PaginatedSurface,
  at: EditorPointPosition
): { part: OoxmlPart; paragraph: OoxmlParagraphNode } | Refusal {
  const session = surface.session;
  const part = partOfNodeId(session, at.paragraphId);
  const paragraph = part ? findNode(part, at.paragraphId) : null;
  if (!part || paragraph?.kind !== 'paragraph') {
    return refused('notFound', 'the position is not a paragraph of the document');
  }
  const story = storyScopeOfNodeId(session, at.paragraphId, { kind: 'body' });
  const active = surface.storyScope();
  if (JSON.stringify(story) !== JSON.stringify(active) || part.name !== at.part) {
    return refused('notFound', 'the position is not in the active story');
  }
  const length = paragraphOffsetIndex(paragraph).length;
  if (!Number.isInteger(at.offset) || at.offset < 0 || at.offset > length) {
    return refused('notFound', 'the offset is outside the paragraph');
  }
  return { part, paragraph };
}

/** `locked` or `bound` when a control that holds the paragraph refuses an edit of its content. */
function ancestorLockRefusal(part: OoxmlPart, paragraphId: string): Refusal | null {
  let id = paragraphId;
  for (let depth = 0; depth <= MAX_ANCESTRY; depth += 1) {
    const parent = parentNodeOf(part, id);
    if (!parent) return null;
    if (parent.kind === 'contentControl') {
      const lock = treeLockRefusal(parent, 'edit');
      if (lock === 'bound') return refused('bound', 'a control bound to data holds the position');
      if (lock) return refused('locked', 'a locked control holds the position');
    }
    id = parent.id;
  }
  return refused('locked', 'the position is nested too deep');
}

/**
 * The refusal of a position before any path check: `notFound` when `at` is not a position of
 * the active story, and `locked` or `bound` when the user cannot edit there. A field also
 * refuses a position strictly inside an inline control. `null` when the site is open.
 */
export function dropSiteRefusal(
  surface: PaginatedSurface,
  at: EditorPointPosition,
  kind: TemplateDropEntry['kind']
): Refusal | null {
  const found = paragraphAt(surface, at);
  if ('ok' in found) return found;
  const { part, paragraph } = found;
  const lock = ancestorLockRefusal(part, paragraph.id);
  if (lock) return lock;
  if (kind === 'field' && insideInlineControl(paragraph, at.offset)) {
    return refused('locked', 'the position is inside another control');
  }
  return null;
}

/**
 * Check whether `entry` can drop at `at`, a position of the active story. A field is valid
 * where a field marker insert at a collapsed caret is valid, and a list where a list table
 * insert is valid. A refusal carries the code that the insert gives there.
 */
export function templateDropCheck(
  context: TemplateDropContext,
  entry: TemplateDropEntry,
  at: EditorPointPosition
): TemplateDropResult {
  const surface = context.surface;
  if (!surface) return refused('no-document', 'no document is open');
  const site = dropSiteRefusal(surface, at, entry.kind);
  if (site) return site;

  const caret = { paragraphId: at.paragraphId, offset: at.offset };
  const scope = context.scopeAt({ anchor: caret, head: caret });
  const written = writtenPathAt(entry.key, scope, context.isValidPath);
  if (!written.ok) return written;

  if (entry.kind === 'field') {
    if (written.list) return refused('invalid-level', 'a list is wrapped, not inserted');
    return { ok: true, path: written.path };
  }
  const type = context.typeOf(catalogKeyOf(entry.key));
  if (type === undefined ? !written.list : type !== 'list') {
    return refused('not-a-list', `"${entry.key}" is not a list`);
  }
  const tableSite = listTableSiteRefusal(surface.session, caret);
  return tableSite ?? { ok: true, path: written.path };
}
