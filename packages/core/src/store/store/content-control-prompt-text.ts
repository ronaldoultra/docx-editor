// The new text of a prompt that a control shows, for `setContentControlProperties`.
//
// A prompt is state, not text: a control under `w:showingPlcHdr` shows it until the first
// keystroke. A report field shows its field name there, so a renamed field shows the new name.
// Split from `tree-op-content-controls.ts`, which is at its line cap.

import { contentControlPropertiesOf } from '../package/content-control-nodes.ts';
import type { OoxmlElement, OoxmlNode, OoxmlPart } from '../package/ooxml-tree.ts';
import { isInlineControl } from './content-control-checkbox.ts';
import { contentWithText } from './tree-op-content-controls.ts';
import { contentControlContentOf } from './tree-op-nodes.ts';

/**
 * The content node of `control` with `text` as its prompt, in the run formatting of the old
 * prompt. Null when there is no text, the control shows its value and not its prompt, or the
 * control is not inline: the op reports a paragraph-local effect, so it keeps every paragraph.
 */
export function promptTextContent(
  part: OoxmlPart,
  control: OoxmlNode,
  text: string | undefined,
  nextId: () => string
): OoxmlElement | null {
  if (text === undefined || !contentControlPropertiesOf(control).showingPlaceholder) return null;
  if (!isInlineControl(part, control.id)) return null;
  const content = contentControlContentOf(control);
  if (!content) return null;
  const children = contentWithText(content, text, nextId, true);
  return children ? ({ ...content, children } as OoxmlElement) : null;
}
