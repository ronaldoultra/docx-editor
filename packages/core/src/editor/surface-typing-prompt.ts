// Which side of a `w:showingPlcHdr` prompt a collapsed caret types on.
//
// A prompt is one unit for the caret: a press on it selects it whole, and a keystroke with it
// selected replaces it. A collapsed caret on its LEADING edge is inside it, so typing there
// replaces it too, unless a replacement just left the caret outside (`outsidePromptId`, bias
// left). A collapsed caret on its TRAILING edge is outside it: the reader put it there by a
// press beside the prompt, End, or an arrow out of the selected prompt. Typing there lands after
// the prompt and keeps it. Before this rule, a prompt at the end of a paragraph took every
// keystroke at that end, so nothing could be typed after it.

import type { OoxmlPart } from '@docx-editor.dev/core/store';
import { promptsIn } from './surface-prompt-deletion.ts';

/** The side of a prompt that a typing plan keeps the text on. */
export interface TypingOutsidePrompt {
  /** The prompt the text lands beside and keeps. */
  readonly outsidePromptId?: string;
  /** `'right'` when the text lands after the prompt. Absent means before it (bias left). */
  readonly outsideBias?: 'left' | 'right';
}

/**
 * The prompt that a collapsed caret at `offset` sits just after, as a typing plan, or null. Only
 * an inline, unlocked prompt counts: a block prompt fills its paragraph, so a caret in that
 * paragraph is always inside it, and a locked prompt keeps its older rules.
 */
export function typingAfterPrompt(
  part: OoxmlPart,
  paragraphId: string,
  offset: number
): Required<TypingOutsidePrompt> | null {
  const prompt = promptsIn(part, paragraphId).find(
    (item) => !item.block && !item.locked && !item.struck && item.end === offset
  );
  return prompt ? { outsidePromptId: prompt.control.id, outsideBias: 'right' } : null;
}

/**
 * The prompt that the caret stays outside of after the write. Text typed BEFORE a prompt leaves
 * the caret on the prompt's leading edge, so that edge stays outside for the next keystroke.
 * Text typed AFTER a prompt moves the caret away from it, so nothing is retained.
 */
export function retainedPromptOf(plan: TypingOutsidePrompt): string | undefined {
  return plan.outsideBias === 'right' ? undefined : plan.outsidePromptId;
}

/** Where the caret lands after `length` characters typed at `offset` beside a kept prompt. */
export function landingAfterPrompt(
  plan: TypingOutsidePrompt,
  offset: number,
  length: number
): number | null {
  return plan.outsideBias === 'right' ? offset + length : null;
}
