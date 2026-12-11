// The drop target of a **Fields** pane drag (`angular-report-designer` "Drop target feedback",
// `report-designer-field-drag` design D1 and D3).
//
// The pane does not compute scope or sites: it resolves the pointer with `positionAtPoint` and
// asks the designer facade with `templateDropCheck`. Neither call moves the selection.
//
// In the `'textbox'` drop mode (`report-designer-textbox-fields` design D5), the text box checks
// of the text blocks pane run first, then the field check at the position under the pointer,
// then the snapped plan of the box.

import type {
  EditorPointPosition,
  TemplateDesigner,
  TemplateDropEntry,
  TemplateDropResult,
} from '@docx-editor.dev/core/editor';
import type { DocxDropFeedbackRect } from '../drop-overlay/drop-feedback.component';
import type { BoxDropPlan } from '../snap/box-drop-plan';
import {
  evaluateTextBlockDropTarget,
  type DocxTextBlockDropReason,
} from '../text-blocks/text-block-insert';

/**
 * Where a dropped value entry of the **Fields** pane goes: `'text'` puts the field in the text
 * flow, and `'textbox'` puts it in a new floating text box.
 *
 * @public
 */
export type DocxReportFieldDropMode = 'text' | 'textbox';

/** The refusal of a pointer that is not over a position of the active story. */
export const OUTSIDE_PAGE_REFUSAL = {
  ok: false,
  code: 'outside-page',
  reason: 'the pointer is not over the open story',
} as const;

/** A place where no text box can go, with the reason of the text blocks pane. */
export interface FieldBoxRefusal {
  readonly ok: false;
  readonly code: 'unsupported';
  readonly reason: DocxTextBlockDropReason;
}

/** The refusal of a drop target. */
export type FieldDropRefusal =
  Extract<TemplateDropResult, { ok: false }> | typeof OUTSIDE_PAGE_REFUSAL | FieldBoxRefusal;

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

/** The invalid variant of a drop target. */
export type FieldDropInvalid = Extract<FieldDropTarget, { valid: false }>;

/** Where a field box would drop: the anchor position and the snapped box, or the refusal. */
export type FieldBoxDropTarget =
  | {
      readonly valid: true;
      readonly position: EditorPointPosition;
      readonly plan: BoxDropPlan;
    }
  | FieldDropInvalid;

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

/**
 * Check a value `entry` as a field box at client pixels `(x, y)`: the text box checks, then the
 * field check at the position under the pointer, then `plan`, which snaps the box. Nothing moves
 * the selection.
 */
export function fieldBoxDropTarget(
  editor: Parameters<typeof evaluateTextBlockDropTarget>[0],
  designer: Pick<TemplateDesigner, 'templateDropCheck'>,
  entry: TemplateDropEntry,
  hostDocument: Document | null | undefined,
  x: number,
  y: number,
  plan: () => BoxDropPlan | null
): FieldBoxDropTarget {
  const box = evaluateTextBlockDropTarget(editor, x, y, hostDocument, 'textbox');
  if (!box.valid) {
    const rect = box.invalidRect ?? outlineAt(hostDocument, x, y);
    if (box.reason === 'outsidePage') {
      return { valid: false, position: null, refusal: OUTSIDE_PAGE_REFUSAL, rect };
    }
    const refusal: FieldBoxRefusal = { ok: false, code: 'unsupported', reason: box.reason };
    return { valid: false, position: null, refusal, rect };
  }
  const check = fieldDropTarget(designer, entry, box.position, hostDocument, x, y);
  if (!check.valid) return check;
  const planned = plan();
  if (!planned) {
    // The text box insert refuses this place: it is not a body paragraph outside a table.
    const refusal: FieldBoxRefusal = { ok: false, code: 'unsupported', reason: 'nonBodyStory' };
    return { valid: false, position: box.position, refusal, rect: outlineAt(hostDocument, x, y) };
  }
  return { valid: true, position: box.position, plan: planned };
}
