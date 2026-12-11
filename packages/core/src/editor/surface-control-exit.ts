// The two caret stops on the trailing edge of an inline content control.
//
// The model has ONE offset for "the end of the control's text" and "just after the control".
// Typing at that offset goes inside the control, as in Word, so a control at the end of a
// paragraph took every keystroke there: the reader could not type after it. Word gives the edge
// two stops, and so does the surface. The caret goes AFTER the control when:
//
// - ArrowRight is pressed on the edge from inside (the caret does not move, it leaves the
//   control); ArrowLeft from after the control goes back inside it;
// - a press lands on the edge from outside the control's painted box.
//
// The side is a surface flag, not a position: any move clears it (`clearPromptBoundary`). The
// typing plan reads it and types after the control with `bias: 'right'`. A prompt
// (`w:showingPlcHdr`) needs no flag: its trailing edge is always outside it
// (`surface-typing-prompt.ts`).

import type {
  NavigationCommand,
  SemanticPosition,
  SemanticSelection,
} from '../layout/semantic-interaction.ts';
import type { ContentControlBoundaryRecord, SemanticLayout } from '../layout/semantic-records.ts';

function collapsedHead(selection: SemanticSelection): SemanticPosition | null {
  const { anchor, head } = selection;
  return anchor.paragraphId === head.paragraphId && anchor.offset === head.offset ? head : null;
}

/** The inline, non-empty controls whose text ends at `position`, outermost first. */
function controlsEndingAt(
  layout: SemanticLayout,
  position: SemanticPosition
): ContentControlBoundaryRecord[] {
  return (layout.contentControls ?? [])
    .filter(
      (control) =>
        control.level === 'inline' &&
        control.range !== undefined &&
        control.range.paragraphId === position.paragraphId &&
        control.range.end === position.offset &&
        control.range.start < control.range.end
    )
    .sort((a, b) => a.nestingDepth - b.nestingDepth);
}

/**
 * The control a press at `position` leaves the caret after, or undefined. The press is outside
 * the control when the control under the pointer is not one that ends there. A prompt is left
 * out: its trailing edge is always outside it.
 */
export function controlExitAtPress(
  layout: SemanticLayout,
  position: SemanticPosition,
  hitControlId: string | null
): string | undefined {
  const ending = controlsEndingAt(layout, position).filter((control) => !control.placeholder);
  if (ending.some((control) => control.id === hitControlId)) return undefined;
  return ending[0]?.id;
}

/** Whether the caret is still on the trailing edge of the control it left. */
export function isAfterControl(
  layout: SemanticLayout,
  selection: SemanticSelection,
  controlId: string | undefined
): boolean {
  const head = controlId === undefined ? null : collapsedHead(selection);
  return head !== null && controlsEndingAt(layout, head).some((c) => c.id === controlId);
}

/**
 * What a horizontal arrow does on a control's trailing edge: `exit` names the control that
 * ArrowRight leaves, `enter` says that ArrowLeft goes back inside. Null when the arrow moves
 * the caret as usual.
 */
export function arrowOnControlEdge(
  layout: SemanticLayout,
  selection: SemanticSelection,
  command: NavigationCommand,
  afterControlId: string | undefined
): { readonly exit: string } | { readonly enter: true } | null {
  const head = collapsedHead(selection);
  if (!head) return null;
  if (afterControlId !== undefined) {
    return command === 'left' && isAfterControl(layout, selection, afterControlId)
      ? { enter: true }
      : null;
  }
  if (command !== 'right') return null;
  const ending = controlsEndingAt(layout, head).filter((control) => !control.placeholder);
  return ending[0] ? { exit: ending[0].id } : null;
}
