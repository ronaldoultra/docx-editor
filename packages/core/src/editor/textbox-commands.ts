import type { TextBoxPlacement } from '../contracts/drawing-snap.ts';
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
import { pinnedAnchorParagraph, templateDesignOn } from './design-pinned-drawing.ts';

/** The client point of an `insertTextBox` drop. */
export interface TextboxClientPoint {
  readonly clientX: number;
  readonly clientY: number;
}

/** The left and top of an `insertTextBox` drop, in points from the margin box of the page. */
export interface TextboxMarginPosition {
  readonly leftPt: number;
  readonly topPt: number;
}

const TEXTBOX_MAX_WIDTH_POINTS = 300;

/** Where a textbox dropped at a client point goes. */
interface TextboxPointTarget {
  readonly paragraphId: string;
  readonly offset: number;
  readonly pageIndex: number;
  /** The pointer, in points from the content box origin of the page. */
  readonly x: number;
  /**
   * The top of the box, in points from the content box origin: the top of the line under the
   * pointer, or the pointer itself where it is above or below that line, such as in the empty
   * part of a page after the last paragraph.
   */
  readonly lineTop: number;
}

function pointTarget(surface: PaginatedSurface, at: TextboxClientPoint): TextboxPointTarget | null {
  if (!Number.isFinite(at.clientX) || !Number.isFinite(at.clientY)) return null;
  const point = surface.pointAt(at.clientX, at.clientY);
  if (!point) return null;
  const { hit } = point;
  const pointerX = point.pointer ? point.pointer.x - point.x : 0;
  const pointerY = point.pointer ? hit.caret.y + point.pointer.y - point.y : hit.caret.y;
  const onLine = pointerY >= hit.caret.y && pointerY <= hit.caret.y + hit.caret.height;
  return {
    paragraphId: hit.position.paragraphId,
    offset: hit.position.offset,
    pageIndex: hit.pageIndex,
    x: hit.caret.x + pointerX,
    lineTop: onLine ? hit.caret.y : pointerY,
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

type LaidOutPage = ReturnType<PaginatedSurface['layout']>['pages'][number];

/** The start width of a textbox anchored in `paragraphId`; `page` is the page under the box. */
function textboxWidth(
  surface: PaginatedSurface,
  paragraphId: string,
  page: LaidOutPage | undefined,
  fit: 'text' | undefined
): number {
  if (fit === 'text' && page) return page.box.width / 2;
  const fragment = surface
    .layout()
    .pages.flatMap((p) => p.fragments)
    .find((f) => f.kind === 'paragraph' && f.paragraphId === paragraphId);
  return Math.min(TEXTBOX_MAX_WIDTH_POINTS, fragment?.box.width ?? TEXTBOX_MAX_WIDTH_POINTS);
}

/** The margin-relative position of a box `width` wide, kept on `page`. */
function marginPositionOf(
  page: LaidOutPage,
  position: TextboxMarginPosition,
  width: number
): TextboxPagePosition {
  const marginX = page.contentBox.x - page.box.x;
  const marginY = page.contentBox.y - page.box.y;
  return {
    xPoints: clamp(marginX + position.leftPt, 0, page.box.width - width) - marginX,
    yPoints: clamp(marginY + position.topPt, 0, page.box.height - TEXTBOX_HEIGHT_POINTS) - marginY,
    relativeFrom: 'margin',
  };
}

/**
 * In report template design view, a new box takes a position from the page, so a list band
 * that grows in a fill does not push it: the drop position, or the top-left corner of the
 * paragraph at the caret. It anchors above the first band of its page when the page has a
 * paragraph there. Null when design view is off.
 */
function designPin(
  surface: PaginatedSurface,
  page: LaidOutPage,
  paragraphId: string,
  width: number,
  position: TextboxPagePosition | null
): { readonly position: TextboxPagePosition; readonly anchorId: string | null } | null {
  if (!templateDesignOn(surface)) return null;
  const insetX = page.contentBox.x - page.box.x;
  const insetY = page.contentBox.y - page.box.y;
  let pagePosition = position;
  if (pagePosition?.relativeFrom === 'margin') {
    pagePosition = {
      xPoints: pagePosition.xPoints + insetX,
      yPoints: pagePosition.yPoints + insetY,
    };
  }
  if (!pagePosition) {
    const fragment = page.fragments.find(
      (f) => f.kind === 'paragraph' && f.paragraphId === paragraphId
    );
    if (!fragment) return null;
    pagePosition = {
      xPoints: clamp(fragment.box.x + insetX, 0, page.box.width - width),
      yPoints: clamp(fragment.box.y + insetY, 0, page.box.height - TEXTBOX_HEIGHT_POINTS),
    };
  }
  const top = pagePosition.yPoints - insetY;
  return { position: pagePosition, anchorId: pinnedAnchorParagraph(surface, page, top) };
}

function positionRefusal(
  at: TextboxClientPoint | undefined,
  position: TextboxMarginPosition | undefined
): Exclude<ExecResult, { ok: true }> | null {
  if (position === undefined) return null;
  if (!at)
    return { ok: false, code: 'invalidArgs', reason: 'A textbox position needs a drop point' };
  if (
    position === null ||
    typeof position !== 'object' ||
    !Number.isFinite(position.leftPt) ||
    !Number.isFinite(position.topPt)
  )
    return { ok: false, code: 'invalidArgs', reason: 'The textbox position must be finite' };
  return null;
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
  at?: TextboxClientPoint,
  position?: TextboxMarginPosition
): Exclude<ExecResult, { ok: true }> | null {
  const invalid = positionRefusal(at, position);
  if (invalid) return invalid;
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
 * The box that {@link insertTextbox} with `at` makes, or null where it refuses. It changes
 * neither the document nor the selection.
 */
export function textboxPlacementAt(
  surface: PaginatedSurface,
  at: TextboxClientPoint,
  fit?: 'text'
): TextBoxPlacement | null {
  if (textboxInsertionRefusal(surface, at)) return null;
  const target = pointTarget(surface, at);
  const page = target ? surface.layout().pages[target.pageIndex] : undefined;
  if (!target || !page) return null;
  const width = textboxWidth(surface, target.paragraphId, page, fit);
  const position = pagePositionOf(surface, target, width);
  if (!position) return null;
  return {
    pageIndex: target.pageIndex,
    leftPt: position.xPoints,
    topPt: position.yPoints,
    widthPt: width,
    heightPt: TEXTBOX_HEIGHT_POINTS,
    marginLeftPt: page.contentBox.x - page.box.x,
    marginTopPt: page.contentBox.y - page.box.y,
  };
}

/** Where a new box goes: its anchor paragraph and offset, its width, and its frame. */
interface TextboxPlan {
  readonly anchorId: string;
  readonly offset: number;
  readonly width: number;
  readonly frame: TextboxPagePosition | undefined;
}

/** The plan of an insert that `textboxInsertionRefusal` allows, or why it cannot go. */
function planTextbox(
  surface: PaginatedSurface,
  at: TextboxClientPoint | undefined,
  fit: 'text' | undefined,
  marginPosition: TextboxMarginPosition | undefined
): TextboxPlan | Exclude<ExecResult, { ok: true }> {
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
  const pages = surface.layout().pages;
  const page = target
    ? pages[target.pageIndex]
    : pages.find((p) =>
        p.fragments.some((f) => f.kind === 'paragraph' && f.paragraphId === paragraphId)
      );
  const width = textboxWidth(surface, paragraphId, page, fit);
  const position = !target
    ? null
    : marginPosition && page
      ? marginPositionOf(page, marginPosition, width)
      : pagePositionOf(surface, target, width);
  if (target && !position)
    return { ok: false, code: 'notFound', reason: 'The page under the point is missing' };
  const pinned = page ? designPin(surface, page, paragraphId, width, position) : null;
  // A dropped box anchors where it lands, so the anchor stays on that page.
  const anchorId = pinned?.anchorId ?? paragraphId;
  const anchorNode = anchorId === paragraphId ? paragraph : findNode(part, anchorId);
  if (!anchorNode || anchorNode.kind !== 'paragraph')
    return { ok: false, code: 'notFound', reason: 'Textbox anchor is missing' };
  const offset = target && anchorId === paragraphId ? target.offset : paragraphLength(anchorNode);
  return { anchorId, offset, width, frame: pinned?.position ?? position ?? undefined };
}

/**
 * The body position where {@link insertTextbox} with these arguments anchors the box, or the
 * refusal of that insert. It changes neither the document nor the selection.
 */
export function textboxAnchorAt(
  surface: PaginatedSurface,
  at: TextboxClientPoint,
  fit?: 'text',
  marginPosition?: TextboxMarginPosition
): { readonly paragraphId: string; readonly offset: number } | Exclude<ExecResult, { ok: true }> {
  const refusal = textboxInsertionRefusal(surface, at, marginPosition);
  if (refusal) return refusal;
  const plan = planTextbox(surface, at, fit, marginPosition);
  return 'ok' in plan ? plan : { paragraphId: plan.anchorId, offset: plan.offset };
}

/**
 * Insert a textbox. Without `at`, it anchors at the end of the paragraph at the caret. With
 * `at`, it anchors at the text position under the point, its left edge at the pointer and its
 * top at the top of the line there (or at the pointer, off that line), kept on the page. With `fit: 'text'`, the box writes
 * `a:spAutoFit` and starts at half the width of the page under it. With `marginPosition` (only
 * with `at`), it anchors to the margin at that offset, kept on the page, with no line alignment.
 */
export function insertTextbox(
  surface: PaginatedSurface,
  at?: TextboxClientPoint,
  fit?: 'text',
  marginPosition?: TextboxMarginPosition
): ExecResult {
  const refusal = textboxInsertionRefusal(surface, at, marginPosition);
  if (refusal) return refusal;
  const plan = planTextbox(surface, at, fit, marginPosition);
  if ('ok' in plan) return plan;
  const { anchorId, offset, width, frame } = plan;
  const part = surface.session.part();
  const allocated = allocateDrawingPropertyId(
    surface.session.currentPackage(),
    surface.collaborationSession()?.identity.actorId
  );
  if (!allocated.ok)
    return { ok: false, code: 'invalidArgs', reason: 'Cannot allocate textbox identity' };
  const before = new Set(textboxStoriesInPart(part).map((story) => story.root.id));
  if (surface.activeScope().kind === 'frame') surface.setActiveScope({ kind: 'body' });
  surface.setSelection({
    anchor: { paragraphId: anchorId, offset },
    head: { paragraphId: anchorId, offset },
  });
  const drawing = buildTextboxDrawing(allocated.id, width, frame, fit);
  const result = surface.applyDrawingOps([
    { op: 'insertDrawing', paragraphId: anchorId, offset, drawing },
  ]);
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
