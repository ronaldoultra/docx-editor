// System fields in the template designer (`report-template-designer`, requirement "Insert a
// system field", design D6).
//
// The issue time is a `dx:sys:now` control, which fill writes in every story. The page number
// and the total page count are Word `PAGE` and `NUMPAGES` fields. Layout paints those only as
// page furniture, so the designer inserts them through the editor's `insertPageField` command
// and inherits its header and footer rule.

import type { EditorCommand } from '../contracts/editor.ts';
import type { SemanticSelection } from '../layout/semantic-interaction.ts';
import type { PaginatedSurface } from './paginated-surface-contract.ts';
import type { TemplateDesignerRefusalCode } from './template-designer-paths.ts';

/** The system fields that the designer inserts. */
export type TemplateSystemField = 'now' | 'page' | 'numPages';

/** The system fields, in the order the fields pane shows them. */
export const TEMPLATE_SYSTEM_FIELDS: readonly TemplateSystemField[] = Object.freeze([
  'page',
  'numPages',
  'now',
]);

/** Why a system field cannot go at a selection. */
export interface TemplateSystemFieldRefusal {
  readonly ok: false;
  readonly code: TemplateDesignerRefusalCode;
  readonly reason: string;
}

function isCollapsed(selection: SemanticSelection): boolean {
  return (
    selection.anchor.paragraphId === selection.head.paragraphId &&
    selection.anchor.offset === selection.head.offset
  );
}

/**
 * Why `field` cannot go at the selection, or null when it can. Every system field goes at a
 * collapsed caret. A page field goes only in an open header or footer.
 */
export function systemFieldRefusal(
  surface: PaginatedSurface | null,
  field: TemplateSystemField,
  selection?: SemanticSelection
): TemplateSystemFieldRefusal | null {
  if (!surface) return { ok: false, code: 'no-document', reason: 'no document is open' };
  if (field !== 'now' && (surface.activeScope?.() ?? { kind: 'body' }).kind !== 'headerFooter') {
    return {
      ok: false,
      code: 'not-in-header-footer',
      reason: 'a page field goes in a header or a footer',
    };
  }
  if (!isCollapsed(selection ?? surface.state().selection)) {
    return { ok: false, code: 'not-collapsed', reason: 'a system field goes at the caret' };
  }
  return null;
}

/** The written path of a system field in a designer result: its tag name or field code. */
export function systemFieldPath(field: TemplateSystemField): string {
  switch (field) {
    case 'now':
      return 'now';
    case 'page':
      return 'PAGE';
    case 'numPages':
      return 'NUMPAGES';
  }
}

/**
 * The editor command that inserts `field`. The issue time is a content-locked plain text
 * control, as a field is, with its title as the prompt.
 */
export function systemFieldCommand(
  field: TemplateSystemField,
  tagPrefix: string,
  title: string
): EditorCommand {
  if (field === 'now') {
    return {
      type: 'insertContentControl',
      subtype: 'plainText',
      tag: `${tagPrefix}sys:now`,
      title,
      placeholder: title,
      lock: 'contentLocked',
      caret: 'after',
    };
  }
  return { type: 'insertPageField', field: field === 'page' ? 'PAGE' : 'NUMPAGES' };
}
