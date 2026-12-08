// The drop target of a **Fields** pane drag (`angular-report-designer` "Drop target feedback",
// `report-designer-field-drag` design D1 and D3).
//
// The pane does not compute scope or sites: it resolves the pointer with `positionAtPoint` and
// asks the designer facade with `templateDropCheck`. Neither call moves the selection.

import type {
  EditorPointPosition,
  TemplateDesigner,
  TemplateDropEntry,
  TemplateDropResult,
} from '@docx-editor.dev/core/editor';
import type { DocxDropFeedbackRect } from '../drop-overlay/drop-feedback.component';

/** The refusal of a pointer that is not over a position of the active story. */
export const OUTSIDE_PAGE_REFUSAL = {
  ok: false,
  code: 'outside-page',
  reason: 'the pointer is not over the open story',
} as const;

/** The refusal of a drop target. */
export type FieldDropRefusal =
  Extract<TemplateDropResult, { ok: false }> | typeof OUTSIDE_PAGE_REFUSAL;

/** Where an entry would drop, and whether the designer accepts it there. */
export type FieldDropTarget =
  | { readonly valid: true; readonly position: EditorPointPosition }
  | {
      readonly valid: false;
      readonly position: EditorPointPosition | null;
      readonly refusal: FieldDropRefusal;
      /** The painted paragraph or table cell under the pointer, or null. */
      readonly rect: DocxDropFeedbackRect | null;
    };

/** What the drop target reads from the editor. */
export interface FieldDropEditor {
  positionAtPoint(clientX: number, clientY: number): EditorPointPosition | null;
}

const CELL_SELECTOR = '.docx-table-cell';
const PARAGRAPH_SELECTOR = '.docx-paragraph-fragment';

/** The painted cell, or else the paragraph, under the pointer, in client pixels. */
function outlineAt(
  hostDocument: Document | null | undefined,
  x: number,
  y: number
): DocxDropFeedbackRect | null {
  // jsdom and some embedded hosts do not implement `elementFromPoint`.
  if (!hostDocument || typeof hostDocument.elementFromPoint !== 'function') return null;
  const hit = hostDocument.elementFromPoint(x, y);
  const region = hit?.closest(CELL_SELECTOR) ?? hit?.closest(PARAGRAPH_SELECTOR) ?? null;
  if (!region) return null;
  const rect = region.getBoundingClientRect();
  return { left: rect.left, top: rect.top, width: rect.width, height: rect.height };
}

/** A key that names a position, so a move inside the same position skips the check. */
export function fieldDropKey(entry: TemplateDropEntry, at: EditorPointPosition | null): string {
  const where = at ? `${at.part}\u0000${at.paragraphId}\u0000${at.offset}` : '';
  return `${entry.kind}\u0000${entry.key}\u0000${where}`;
}

/** Check `entry` at a position, which `positionAtPoint` gave for client pixels `(x, y)`. */
export function fieldDropTarget(
  designer: Pick<TemplateDesigner, 'templateDropCheck'>,
  entry: TemplateDropEntry,
  position: EditorPointPosition | null,
  hostDocument: Document | null | undefined,
  x: number,
  y: number
): FieldDropTarget {
  const result = position ? designer.templateDropCheck(entry, position) : OUTSIDE_PAGE_REFUSAL;
  if (position && result.ok) return { valid: true, position };
  return {
    valid: false,
    position,
    refusal: result as FieldDropRefusal,
    rect: outlineAt(hostDocument, x, y),
  };
}
