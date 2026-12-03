// The UTF-16 span of each inline content control in one paragraph, in model offsets.
//
// The content control enumeration and the template designer both address an inline control by
// its paragraph and offsets. Its own module because `content-controls.ts` sits at its line cap.

import type { OoxmlElement, OoxmlNode } from '../store/package/ooxml-tree.ts';
import { isInlineRunContainer, MAX_INLINE_CONTAINER_DEPTH } from '../store/package/ooxml-shared.ts';
import { paragraphInlineLengthOf } from '../store/store/tree-op-segments.ts';
import {
  contentControlContentChildren,
  isContentControl as isContentControlNode,
} from '../store/package/content-control-walk.ts';

export type InlineControlRange = {
  readonly control: OoxmlElement;
  readonly start: number;
  readonly end: number;
  readonly depth: number;
};

/**
 * Every inline control's UTF-16 span inside one paragraph.
 *
 * Affinity at boundaries is half-open: a caret at `start` is inside, at `end` is outside. When
 * nested controls share an edge, the inner control yields at its exclusive end so the outer
 * control owns that offset.
 */
export function inlineControlRangesOf(paragraph: OoxmlElement): InlineControlRange[] {
  const ranges: InlineControlRange[] = [];
  if (paragraph.kind !== 'paragraph') return ranges;

  const walk = (
    children: readonly OoxmlNode[],
    offset: number,
    depth: number,
    containerDepth: number
  ): number => {
    if (containerDepth >= MAX_INLINE_CONTAINER_DEPTH) return offset;
    let position = offset;
    for (const child of children) {
      if (child.kind === 'paragraphProperties') continue;
      if (child.kind === 'run') {
        position += paragraphInlineLengthOf(paragraph, child);
        continue;
      }
      if (isInlineRunContainer(child)) {
        position = walk(child.children, position, depth, containerDepth + 1);
        continue;
      }
      if (isContentControlNode(child)) {
        // A control reached at the shared container cap is opaque and contributes zero length.
        const start = position;
        const nextDepth = depth + 1;
        position = walk(
          contentControlContentChildren(child),
          position,
          nextDepth,
          containerDepth + 1
        );
        ranges.push({ control: child, start, end: position, depth: nextDepth });
        continue;
      }
      position += paragraphInlineLengthOf(paragraph, child);
    }
    return position;
  };

  walk(paragraph.children, 0, -1, 0);
  return ranges;
}
