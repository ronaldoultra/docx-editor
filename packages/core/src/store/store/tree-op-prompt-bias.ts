import type { OoxmlNode, OoxmlParagraphNode } from '../package/ooxml-tree.ts';
import { insertionDestination, paragraphOffsetIndex } from './tree-op-segments.ts';

/** An explicit left bias keeps a leading control outside the resolved insertion path. */
export function insertsBeforePrompt(
  paragraph: OoxmlParagraphNode,
  offset: number,
  control: OoxmlNode,
  bias?: 'left' | 'right'
): boolean {
  return (
    bias === 'left' &&
    paragraphOffsetIndex(paragraph).spanOf(control)?.start === offset &&
    !insertionDestination(paragraph, offset, null, bias).path.has(control.id)
  );
}

/**
 * An explicit right bias at a prompt's trailing edge types AFTER the prompt and keeps it, the
 * mirror of {@link insertsBeforePrompt}. A caret the reader placed past the control, by a press
 * beside it or an arrow out of it, is outside it; without this, a prompt at the end of a
 * paragraph swallowed every keystroke there, so nothing could follow it.
 */
export function insertsAfterPrompt(
  paragraph: OoxmlParagraphNode,
  offset: number,
  control: OoxmlNode,
  bias?: 'left' | 'right'
): boolean {
  if (bias !== 'right') return false;
  const span = paragraphOffsetIndex(paragraph).spanOf(control);
  return (
    span !== null &&
    span !== undefined &&
    span.start !== span.end &&
    span.end === offset &&
    !insertionDestination(paragraph, offset, null, bias).path.has(control.id)
  );
}

/** Whether a biased insertion at `offset` lands beside the prompt `control` and keeps it. */
export function insertsBesidePrompt(
  paragraph: OoxmlParagraphNode,
  offset: number,
  control: OoxmlNode,
  bias?: 'left' | 'right'
): boolean {
  return (
    insertsBeforePrompt(paragraph, offset, control, bias) ||
    insertsAfterPrompt(paragraph, offset, control, bias)
  );
}
