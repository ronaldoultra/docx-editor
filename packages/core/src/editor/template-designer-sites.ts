// Site checks shared by the template designer inserts and the drop check
// (`report-designer-field-drag` design D1).

import type { OoxmlParagraphNode } from '../store/package/ooxml-tree.ts';
import { paragraphOffsetIndex } from '../store/store/tree-op-segments.ts';

/** True when `offset` is strictly inside an inline content control of the paragraph. */
export function insideInlineControl(paragraph: OoxmlParagraphNode, offset: number): boolean {
  const index = paragraphOffsetIndex(paragraph);
  return paragraph.children.some((child) => {
    if (child.kind !== 'contentControl') return false;
    const span = index.spanOf(child);
    return span !== null && span.start < offset && offset < span.end;
  });
}
