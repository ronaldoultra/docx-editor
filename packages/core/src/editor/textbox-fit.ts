// `fitTextBoxToText`: size a floating text box to its text, as Word's "Resize shape to fit text"
// does when the box is first filled.
//
// The width is the widest line of the story laid out without wrapping, plus the insets, at most
// half the width of the page under the box. The height is the height of the text laid out again
// at that width. The command writes the size with one `resizeDrawing` op and no `textFit`, so a
// box with `a:spAutoFit` keeps it and its height follows later edits. When the new height passes
// the bottom of the page, a `positionDrawing` op in the same commit moves the box up. The width
// stays fixed after the fit: typing wraps at the right edge.

import type { ExecResult } from '../contracts/editor.ts';
import type { PageRecord } from '../layout/semantic-records.ts';
import type { AnchoredDrawingRecord } from '../layout/drawing-layout.ts';
import { layoutTextboxStory } from '../layout/textbox-story-layout.ts';
import {
  createDrawingRelationshipResolver,
  DEFAULT_DRAWING_PROJECTION_LIMITS,
  DEFAULT_SUPPORTED_MC_REQUIRES,
  projectDrawing,
  type DrawingPositionInput,
  type DrawingProjection,
} from '../store/package/drawing-projection.ts';
import { findNode } from '../store/package/ooxml-edit.ts';
import type { DrawingTreeDocOp } from '../store/store/tree-op-types.ts';
import { commandProtectionRefusal } from './command-protection.ts';
import type { PaginatedSurface } from './paginated-surface-contract.ts';
import { createSurfaceStyleDeps } from './surface-pages.ts';
import { partOfNodeId } from './surface-scope.ts';

type Refusal = Exclude<ExecResult, { ok: true }>;

const EMU_PER_POINT = 12_700;

/** The text box a fit acts on: its drawing, its projection, and where it is laid out. */
interface FitTarget {
  readonly drawingNodeId: string;
  readonly projection: DrawingProjection;
  readonly page: PageRecord;
  readonly record: AnchoredDrawingRecord;
}

function unsupported(reason: string): Refusal {
  return { ok: false, code: 'unsupported', reason };
}

function laidOutBox(
  surface: PaginatedSurface,
  drawingNodeId: string
): { page: PageRecord; record: AnchoredDrawingRecord } | null {
  for (const page of surface.layout().pages) {
    const record = page.anchoredDrawings?.find((d) => d.drawingNodeId === drawingNodeId);
    if (record) return { page, record };
  }
  return null;
}

/** The text box a fit acts on, or why the fit is refused. */
function fitTarget(surface: PaginatedSurface, drawingNodeId?: string): FitTarget | Refusal {
  const mode = surface.editingMode();
  if (mode === 'view') return unsupported('the document is read-only');
  if (mode === 'suggest') return unsupported('a text box cannot be resized in suggesting mode');
  const protectedWrite = commandProtectionRefusal(
    { type: 'fitTextBoxToText', ...(drawingNodeId !== undefined ? { drawingNodeId } : {}) },
    surface
  );
  if (protectedWrite) return protectedWrite;
  const scope = surface.activeScope();
  const id = drawingNodeId ?? (scope.kind === 'frame' ? scope.drawingNodeId : undefined);
  if (id === undefined) return unsupported('the caret is not in a text box');
  const part = partOfNodeId(surface.session, id) ?? surface.session.part();
  const drawing = findNode(part, id);
  if (!drawing || drawing.kind !== 'drawing')
    return unsupported('the drawing is not a floating text box');
  const projection = projectDrawing(drawing, {
    ownerPartName: part.name,
    supportedMcRequires: DEFAULT_SUPPORTED_MC_REQUIRES,
    limits: DEFAULT_DRAWING_PROJECTION_LIMITS,
    resolveRelationship: createDrawingRelationshipResolver(
      surface.session.currentPackage(),
      part.name
    ),
  });
  if (!projection?.textboxStory || projection.kind !== 'anchored')
    return unsupported('the drawing is not a floating text box');
  const placed = laidOutBox(surface, id);
  if (!placed) return unsupported('the text box is not laid out in the body');
  return { drawingNodeId: id, projection, ...placed };
}

/** The refusal `can` reports for `fitTextBoxToText`, or null when it applies. */
export function textboxFitRefusal(
  surface: PaginatedSurface | null,
  drawingNodeId?: string
): Refusal | null {
  if (!surface) return { ok: false, code: 'notFound', reason: 'no document is loaded' };
  const target = fitTarget(surface, drawingNodeId);
  return 'ok' in target ? target : null;
}

/** The fitted size of the box, in points, or null when its story has no text. */
function fittedSize(
  surface: PaginatedSurface,
  target: FitTarget
): { width: number; height: number } | null {
  const measurer = surface.textMeasurer?.();
  const story = target.projection.textboxStory;
  if (!measurer || !story) return null;
  const deps = createSurfaceStyleDeps(surface.session);
  const defaultTabStopPt = deps.defaultTabStopPt();
  const compatibilityMode = deps.compatibilityMode?.();
  // The `noWrap` path lays the story out at an unbounded measure, takes the widest line, and
  // lays it out again at that width capped at half the page; the fit gives the height.
  const layout = layoutTextboxStory(
    {
      ...target.projection,
      textboxStory: { ...story, noWrap: true, fitHeightToText: true },
    },
    {
      measurer,
      producer: 'textbox-fit',
      styleCascade: deps.styleCascade(),
      numberingIndex: deps.numberingIndex(),
      defaultTabStopPt,
      ...(compatibilityMode !== undefined ? { compatibilityMode } : {}),
      maxUnwrappedBoxWidthPt: target.page.box.width / 2,
    }
  );
  if (!layout || layout.extentWidth === undefined || layout.extentHeight === undefined) return null;
  return { width: layout.extentWidth, height: layout.extentHeight };
}

/** A position that keeps the box bottom on the page, or null when it already is. */
function keptOnPage(target: FitTarget, height: number): DrawingPositionInput | null {
  const { page, record, projection } = target;
  const top = record.y + page.contentBox.y - page.box.y;
  if (top + height <= page.box.height + 0.01) return null;
  const position = projection.position;
  if (!position || projection.anchor?.simplePos) return null;
  return {
    mode: 'frame',
    ...(position.horizontal.offsetEmu !== null
      ? { horizontalEmu: position.horizontal.offsetEmu }
      : {}),
    relativeToH: position.horizontal.relativeFrom,
    verticalEmu: Math.round(Math.max(0, page.box.height - height) * EMU_PER_POINT),
    relativeToV: 'page',
  };
}

/**
 * Size a text box to its text, as one undo step that keeps the caret where it is. Without
 * `drawingNodeId`, the command acts on the text box of the active `frame` scope. A story with
 * no text keeps its size and returns `{ ok: true, changed: false }`.
 */
export function fitTextBoxToText(surface: PaginatedSurface, drawingNodeId?: string): ExecResult {
  const target = fitTarget(surface, drawingNodeId);
  if ('ok' in target) return target;
  const size = fittedSize(surface, target);
  if (!size) return { ok: true, changed: false };
  const cx = Math.max(1, Math.round(size.width * EMU_PER_POINT));
  const cy = Math.max(1, Math.round(size.height * EMU_PER_POINT));
  const current = target.projection.extentEmu;
  const position = keptOnPage(target, size.height);
  if (cx === current.cx && cy === current.cy && !position) return { ok: true, changed: false };
  const ops: DrawingTreeDocOp[] = [
    { op: 'resizeDrawing', drawingNodeId: target.drawingNodeId, extentEmu: { cx, cy } },
  ];
  if (position) ops.push({ op: 'positionDrawing', drawingNodeId: target.drawingNodeId, position });
  const result = surface.applyDrawingOps(ops);
  if (result.rejected)
    return {
      ok: false,
      code: 'invalidArgs',
      reason: typeof result.reason === 'string' ? result.reason : 'the text box fit was refused',
    };
  return { ok: true, changed: result.committed };
}
