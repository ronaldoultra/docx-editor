// The range a NEW picture control may wrap (store lane).
//
// A picture control holds one picture and nothing else: Word replaces its content whole when a
// person picks another image. So `insertContentControl` with the type `picture` only WRAPS a
// range that is exactly one inline picture. It never authors an empty picture control, because
// that would need an image part that the op cannot carry. `report-template-designer` §1.3.

import { drawingGraphicKind } from '../package/drawing-graphic-kind.ts';
import { WP_NAMESPACE_URI } from '../package/ooxml-shared.ts';
import type { OoxmlNode, OoxmlParagraphNode } from '../package/ooxml-tree.ts';
import { paragraphOffsetIndex } from './tree-op-segments.ts';
import type { TreeOpRejection } from './tree-op-types.ts';

/** Whether a `w:drawing` sits in the text line (`wp:inline`), not anchored to the page. */
function isInlineDrawing(drawing: OoxmlNode): boolean {
  if (drawing.kind !== 'drawing') return false;
  return drawing.children.some(
    (child) =>
      child.kind === 'inlineDrawing' ||
      (child.kind === 'generic' &&
        child.namespaceUri === WP_NAMESPACE_URI &&
        child.localName === 'inline')
  );
}

/**
 * `invalidArgs` unless `[start, end)` of the paragraph is exactly one inline picture: one atom,
 * a `w:drawing` with `wp:inline`, and a `pic:pic` graphic. A caret, text, a second drawing, a
 * floating picture, a chart, or a shape is refused. Null when the range is a picture.
 */
export function pictureRangeRefusal(
  paragraph: OoxmlParagraphNode,
  start: number,
  end: number
): TreeOpRejection | null {
  if (end - start !== 1) return 'invalidArgs';
  const inside = paragraphOffsetIndex(paragraph).segments.filter(
    (segment) => segment.start < end && segment.end > start
  );
  if (inside.length !== 1) return 'invalidArgs';
  const { node } = inside[0]!;
  if (node.kind !== 'drawing' || !isInlineDrawing(node)) return 'invalidArgs';
  return drawingGraphicKind(node) === 'picture' ? null : 'invalidArgs';
}
