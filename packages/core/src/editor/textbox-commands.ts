import type { ExecResult } from '../contracts/editor.ts';
import type { PaginatedSurface } from './paginated-surface-contract.ts';
import { allocateDrawingPropertyId } from '../store/package/drawing-package-edit.ts';
import {
  buildTextboxDrawing,
  TEXTBOX_HEIGHT_POINTS,
  type TextboxPagePosition,
} from '../store/package/textbox-drawing-builder.ts';
import { textboxStoriesInPart } from '../store/package/textbox-stories.ts';
import { findNode } from '../store/package/ooxml-edit.ts';
import { paragraphLength } from '../store/store/tree-op-segments.ts';

/** The client point of an `insertTextBox` drop. */
export interface TextboxClientPoint {
  readonly clientX: number;
  readonly clientY: number;
}

const TEXTBOX_MAX_WIDTH_POINTS = 300;

/** Where a textbox dropped at a client point goes. */
interface TextboxPointTarget {
  readonly paragraphId: string;
  readonly offset: number;
  readonly pageIndex: number;
  /** The pointer, in points from the content box origin of the page. */
  readonly x: number;
  /** The top of the line under the pointer, in points from the content box origin. */
  readonly lineTop: number;
}

function pointTarget(surface: PaginatedSurface, at: TextboxClientPoint): TextboxPointTarget | null {
  if (!Number.isFinite(at.clientX) || !Number.isFinite(at.clientY)) return null;
  const point = surface.pointAt(at.clientX, at.clientY);
  if (!point) return null;
  const { hit } = point;
  const pointerX = point.pointer ? point.pointer.x - point.x : 0;
  return {
    paragraphId: hit.position.paragraphId,
    offset: hit.position.offset,
    pageIndex: hit.pageIndex,
    x: hit.caret.x + pointerX,
    lineTop: hit.caret.y,
  };
}

function clamp(value: number, min: number, max: number): number {
  return Math.min(Math.max(value, min), Math.max(min, max));
}

/** The page offset of a box whose top-left corner goes at `target`, kept on the page. */
function pagePositionOf(
  surface: PaginatedSurface,
  target: TextboxPointTarget,
  width: number
): TextboxPagePosition | null {
  const page = surface.layout().pages[target.pageIndex];
  if (!page) return null;
  const x = target.x + page.contentBox.x - page.box.x;
  const y = target.lineTop + page.contentBox.y - page.box.y;
  return {
    xPoints: clamp(x, 0, page.box.width - width),
    yPoints: clamp(y, 0, page.box.height - TEXTBOX_HEIGHT_POINTS),
  };
}

function bodyParagraphLaidOut(surface: PaginatedSurface, id: string): boolean {
  return surface
    .layout()
    .pages.some((page) =>
      page.fragments.some(
        (fragment) => fragment.kind === 'paragraph' && fragment.paragraphId === id
      )
    );
}

export function textboxInsertionRefusal(
  surface: PaginatedSurface,
  at?: TextboxClientPoint
): Exclude<ExecResult, { ok: true }> | null {
  const scope = surface.activeScope();
  if (surface.editingMode() !== 'edit' || (scope.kind !== 'body' && scope.kind !== 'frame'))
    return {
      ok: false,
      code: 'unsupported',
      reason: 'Textboxes can only be inserted in body editing mode',
    };
  if (at) {
    const target = pointTarget(surface, at);
    if (!target || !bodyParagraphLaidOut(surface, target.paragraphId))
      return {
        ok: false,
        code: 'unsupported',
        reason: 'Drop the textbox on a body paragraph outside a table',
      };
    return null;
  }
  const id =
    scope.kind === 'frame' ? scope.hostParagraphId : surface.state().selection.head.paragraphId;
  if (!bodyParagraphLaidOut(surface, id))
    return {
      ok: false,
      code: 'unsupported',
      reason: 'Select a body paragraph outside a table to insert a textbox',
    };
  return null;
}

/**
 * Insert a textbox. Without `at`, it anchors at the end of the paragraph at the caret. With
 * `at`, it anchors at the text position under the point, its left edge at the pointer and its
 * top at the top of the line there, kept on the page. With `fit: 'text'`, the box writes
 * `a:spAutoFit` and starts at half the width of the page under it.
 */
export function insertTextbox(
  surface: PaginatedSurface,
  at?: TextboxClientPoint,
  fit?: 'text'
): ExecResult {
  const refusal = textboxInsertionRefusal(surface, at);
  if (refusal) return refusal;
  const scope = surface.activeScope();
  const target = at ? pointTarget(surface, at) : null;
  const paragraphId = target
    ? target.paragraphId
    : scope.kind === 'frame'
      ? scope.hostParagraphId
      : surface.state().selection.head.paragraphId;
  const part = surface.session.part();
  const paragraph = findNode(part, paragraphId);
  if (!paragraph || paragraph.kind !== 'paragraph')
    return { ok: false, code: 'notFound', reason: 'Textbox anchor is missing' };
  const allocated = allocateDrawingPropertyId(
    surface.session.currentPackage(),
    surface.collaborationSession()?.identity.actorId
  );
  if (!allocated.ok)
    return { ok: false, code: 'invalidArgs', reason: 'Cannot allocate textbox identity' };
  const before = new Set(textboxStoriesInPart(part).map((story) => story.root.id));
  const pages = surface.layout().pages;
  const isAnchor = (fragment: (typeof pages)[number]['fragments'][number]): boolean =>
    fragment.kind === 'paragraph' && fragment.paragraphId === paragraphId;
  const fragment = pages.flatMap((page) => page.fragments).find(isAnchor);
  const page = target ? pages[target.pageIndex] : pages.find((p) => p.fragments.some(isAnchor));
  const width =
    fit === 'text' && page
      ? page.box.width / 2
      : Math.min(TEXTBOX_MAX_WIDTH_POINTS, fragment?.box.width ?? TEXTBOX_MAX_WIDTH_POINTS);
  const position = target ? pagePositionOf(surface, target, width) : null;
  if (target && !position)
    return { ok: false, code: 'notFound', reason: 'The page under the point is missing' };
  if (scope.kind === 'frame') surface.setActiveScope({ kind: 'body' });
  // A dropped box anchors where it lands, so the anchor stays on that page.
  const offset = target ? target.offset : paragraphLength(paragraph);
  surface.setSelection({ anchor: { paragraphId, offset }, head: { paragraphId, offset } });
  const drawing = buildTextboxDrawing(allocated.id, width, position ?? undefined, fit);
  const result = surface.applyDrawingOps([{ op: 'insertDrawing', paragraphId, offset, drawing }]);
  if (result.rejected)
    return {
      ok: false,
      code: 'invalidArgs',
      reason: result.reason ?? 'Textbox insertion was refused',
    };
  const story = textboxStoriesInPart(surface.session.part()).find(
    (story) => !before.has(story.root.id)
  );
  if (story)
    surface.setActiveScope({
      kind: 'frame',
      id: story.root.id,
      drawingNodeId: story.drawingNodeId,
      hostParagraphId: story.hostParagraphId,
    });
  surface.focus();
  return { ok: true, changed: result.committed };
}
