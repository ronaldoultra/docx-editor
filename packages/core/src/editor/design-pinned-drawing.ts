// Report template design view pins floating drawings to the page (`report-template-designer`).
//
// A list band grows when the report fills, so the text below it moves down. A floating drawing
// whose position counts from its anchor paragraph, or whose anchor sits below a band, moves
// with that text. In design view a floating drawing that the user inserts or moves takes a
// position from the page on both axes. When the page has a body paragraph above its first
// band, that paragraph also becomes the anchor, so a fill does not carry the drawing to a
// later page either.

import { contentControlsInLayout } from '@docx-editor.dev/core/layout';
import type { DrawingPositionInput } from '../store/package/drawing-projection.ts';
import type { OoxmlDrawingNode, OoxmlNode } from '../store/package/ooxml-tree.ts';
import { findNode, parentNodeOf } from '../store/package/ooxml-edit.ts';
import { drawingAnchorLocked, drawingWithPosition } from '../store/store/tree-op-drawings.ts';
import type { DrawingTreeDocOp } from '../store/store/tree-op-types.ts';
import type { AnchoredDrawingRecord } from '../layout/drawing-layout.ts';
import type { PaginatedSurface } from './paginated-surface-contract.ts';

const EMU_PER_POINT = 12_700;

type LaidOutPage = ReturnType<PaginatedSurface['layout']>['pages'][number];

/** True when the surface shows the report template design view. */
export function templateDesignOn(surface: PaginatedSurface): boolean {
  return surface.templateDesign() !== null;
}

/** The top of the first band fragment on the page, in content points; Infinity for none. */
function firstBandTop(surface: PaginatedSurface, pageIndex: number): number {
  const view = surface.templateDesign();
  if (!view) return Infinity;
  let top = Infinity;
  for (const control of contentControlsInLayout(surface.layout())) {
    if (control.tag === undefined || !view.markerOf(control.tag)?.band) continue;
    for (const fragment of control.fragments) {
      if (fragment.pageIndex === pageIndex) top = Math.min(top, fragment.box.y);
    }
  }
  return top;
}

/**
 * The paragraph that holds a pinned drawing on this page: a body paragraph that starts on the
 * page above its first band. Of those, the last one that starts at or above `top`, else the
 * first. Null when no paragraph starts above the bands, such as a page that opens with a table.
 */
export function pinnedAnchorParagraph(
  surface: PaginatedSurface,
  page: LaidOutPage,
  top: number
): string | null {
  const bandTop = firstBandTop(surface, page.index);
  const candidates: { readonly id: string; readonly y: number }[] = [];
  for (const fragment of page.fragments) {
    if (fragment.kind !== 'paragraph' || fragment.positionedFrame || fragment.outOfFlow) continue;
    if (fragment.fragmentIndex !== 0 || fragment.box.y >= bandTop) continue;
    candidates.push({ id: fragment.paragraphId, y: fragment.box.y });
  }
  if (candidates.length === 0) return null;
  const above = candidates.filter((candidate) => candidate.y <= top);
  return (above[above.length - 1] ?? candidates[0]!).id;
}

/** The anchored record of a drawing and its page, or null when it is not laid out. */
function recordOf(
  surface: PaginatedSurface,
  drawingNodeId: string
): { readonly page: LaidOutPage; readonly record: AnchoredDrawingRecord } | null {
  for (const page of surface.layout().pages) {
    const record = page.anchoredDrawings?.find((d) => d.drawingNodeId === drawingNodeId);
    if (record) return { page, record };
  }
  return null;
}

/**
 * The position from the page that puts the drawing where `position` moves it. Null for a
 * simple position, a position against the character or line, or a position that names
 * another frame than the drawing has: the user chose that frame.
 */
function pagePositionOf(
  page: LaidOutPage,
  record: AnchoredDrawingRecord,
  position: DrawingPositionInput
): { readonly position: DrawingPositionInput; readonly top: number } | null {
  if (position.mode !== 'frame') return null;
  if (record.horizontalFrame === 'character' || record.verticalFrame === 'line') return null;
  if (position.relativeToH !== undefined && position.relativeToH !== record.horizontalFrame)
    return null;
  if (position.relativeToV !== undefined && position.relativeToV !== record.verticalFrame)
    return null;
  const left =
    position.horizontalEmu !== undefined
      ? record.horizontalFrameOrigin + position.horizontalEmu / EMU_PER_POINT
      : record.x;
  const top =
    position.verticalEmu !== undefined
      ? record.verticalFrameOrigin + position.verticalEmu / EMU_PER_POINT
      : record.y;
  if (!Number.isFinite(left) || !Number.isFinite(top)) return null;
  const insetX = page.contentBox.x - page.box.x;
  const insetY = page.contentBox.y - page.box.y;
  return {
    top,
    position: Object.freeze({
      mode: 'frame' as const,
      relativeToH: 'page' as const,
      relativeToV: 'page' as const,
      horizontalEmu: Math.round((left + insetX) * EMU_PER_POINT),
      verticalEmu: Math.round((top + insetY) * EMU_PER_POINT),
    }),
  };
}

function drawingIdsIn(node: OoxmlNode, into: Set<string>): Set<string> {
  if (node.kind === 'drawing') into.add(node.id);
  if ('children' in node) for (const child of node.children) drawingIdsIn(child, into);
  return into;
}

/** The ops that pin the drawing: a new position, and a new anchor when one is better. */
function pinOps(
  surface: PaginatedSurface,
  drawing: OoxmlDrawingNode,
  position: DrawingPositionInput,
  anchorParagraphId: string,
  target: string | null
): readonly DrawingTreeDocOp[] | null {
  const part = surface.session.part();
  const keep: DrawingTreeDocOp[] = [{ op: 'positionDrawing', drawingNodeId: drawing.id, position }];
  if (target === null || target === anchorParagraphId || drawingAnchorLocked(drawing)) return keep;
  if (parentNodeOf(part, drawing.id)?.kind !== 'run') return keep;
  const targetNode = findNode(part, target);
  if (!targetNode || targetNode.kind !== 'paragraph') return keep;
  let scratch = 0;
  const moved = drawingWithPosition(drawing, position, () => `pin-${++scratch}`);
  if (!moved) return null;
  return [
    { op: 'deleteDrawing', drawingNodeId: drawing.id },
    { op: 'insertDrawing', paragraphId: target, offset: 0, drawing: moved },
  ];
}

/**
 * In design view, moves a floating body drawing to where `position` puts it, as a position
 * from the page, and anchors it above the first band of its page when it can. Keeps the
 * drawing selected. False when design view is off or the drawing cannot be pinned: the plain
 * move then applies.
 */
export function pinMovedDrawingInDesign(
  surface: PaginatedSurface,
  drawingNodeId: string,
  position: DrawingPositionInput
): boolean {
  if (!templateDesignOn(surface)) return false;
  if (surface.storyScope().kind !== 'body' || surface.editingMode() !== 'edit') return false;
  const found = recordOf(surface, drawingNodeId);
  if (!found) return false;
  const pinned = pagePositionOf(found.page, found.record, position);
  if (!pinned) return false;
  const part = surface.session.part();
  const drawing = findNode(part, drawingNodeId);
  if (!drawing || drawing.kind !== 'drawing') return false;
  const target = pinnedAnchorParagraph(surface, found.page, pinned.top);
  const ops = pinOps(
    surface,
    drawing as OoxmlDrawingNode,
    pinned.position,
    found.record.anchorParagraphId,
    target
  );
  if (!ops) return false;
  const targetNode = target ? findNode(part, target) : null;
  const before = targetNode ? drawingIdsIn(targetNode, new Set()) : new Set<string>();
  if (surface.applyDrawingOps(ops).rejected) return false;
  if (target && ops[0]?.op === 'deleteDrawing') {
    const paragraph = findNode(surface.session.part(), target);
    const moved = paragraph
      ? [...drawingIdsIn(paragraph, new Set())].find((id) => !before.has(id))
      : undefined;
    if (moved) surface.selectDrawing(moved, target);
  }
  return true;
}
