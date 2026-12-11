// The snap solver: moves a box on each axis to the nearest target within the threshold.
// DOM-free and pure: the same input gives the same output, so a drag preview is the committed
// result. The box size never changes.

import type {
  DrawingSnapBox,
  DrawingSnapGuide,
  DrawingSnapResult,
  DrawingSnapTargetKind,
} from '../contracts/drawing-snap.ts';
import type { PageSnapTargets, SnapGrid, SnapTarget } from './snap-targets.ts';

/** On a tie, the kind with the smaller rank wins. */
const KIND_RANK: Readonly<Record<DrawingSnapTargetKind, number>> = {
  object: 0,
  line: 1,
  page: 2,
  grid: 3,
};

/** Two distances closer than this are a tie, so float noise does not decide. */
const TIE_EPSILON = 1e-6;

interface AxisSnap {
  /** How far the box moves on this axis. */
  readonly offset: number;
  readonly distance: number;
  readonly positionPt: number;
  readonly kind: DrawingSnapTargetKind;
  /** The span of the target on the other axis, or null for a grid point. */
  readonly span: { readonly fromPt: number; readonly toPt: number } | null;
}

/** True when `candidate` is better than `best`: nearer, or a tie that the fixed order wins. */
function better(candidate: AxisSnap, best: AxisSnap | null): boolean {
  if (best === null) return true;
  const delta = candidate.distance - best.distance;
  if (delta < -TIE_EPSILON) return true;
  if (delta > TIE_EPSILON) return false;
  const rank = KIND_RANK[candidate.kind] - KIND_RANK[best.kind];
  if (rank !== 0) return rank < 0;
  return candidate.positionPt < best.positionPt;
}

/** The nearest point of `grid` to `edge`, by arithmetic, or null for an unusable grid. */
function nearestGridPoint(grid: SnapGrid, edge: number): number | null {
  if (!Number.isFinite(grid.spacingPt) || grid.spacingPt <= 0) return null;
  if (!Number.isFinite(grid.originPt)) return null;
  let index = Math.round((edge - grid.originPt) / grid.spacingPt);
  if (grid.minIndex !== undefined && index < grid.minIndex) index = grid.minIndex;
  if (grid.maxIndex !== undefined && index > grid.maxIndex) index = grid.maxIndex;
  return grid.originPt + index * grid.spacingPt;
}

function solveAxis(
  start: number,
  size: number,
  targets: readonly SnapTarget[],
  grids: readonly SnapGrid[],
  thresholdPt: number
): AxisSnap | null {
  let best: AxisSnap | null = null;
  // The start, the center, and the end of the box.
  for (const edge of [start, start + size / 2, start + size]) {
    for (const target of targets) {
      const distance = Math.abs(target.positionPt - edge);
      if (!(distance <= thresholdPt)) continue;
      const candidate: AxisSnap = {
        offset: target.positionPt - edge,
        distance,
        positionPt: target.positionPt,
        kind: target.kind,
        span: { fromPt: target.fromPt, toPt: target.toPt },
      };
      if (better(candidate, best)) best = candidate;
    }
    for (const grid of grids) {
      const point = nearestGridPoint(grid, edge);
      if (point === null) continue;
      const distance = Math.abs(point - edge);
      if (!(distance <= thresholdPt)) continue;
      const candidate: AxisSnap = {
        offset: point - edge,
        distance,
        positionPt: point,
        kind: 'grid',
        span: null,
      };
      if (better(candidate, best)) best = candidate;
    }
  }
  return best;
}

/**
 * The guide of one snapped axis. A grid guide spans only the box edge. Every other guide spans
 * the box and the target on the other axis.
 */
function guideOf(
  axis: 'x' | 'y',
  snap: AxisSnap,
  boxFrom: number,
  boxTo: number
): DrawingSnapGuide {
  const fromPt = snap.span === null ? boxFrom : Math.min(boxFrom, snap.span.fromPt);
  const toPt = snap.span === null ? boxTo : Math.max(boxTo, snap.span.toPt);
  return { axis, positionPt: snap.positionPt, fromPt, toPt, kind: snap.kind };
}

/**
 * Snap `box` to `targets`. Each axis snaps on its own to the nearest target within
 * `thresholdPt`. On a tie, `object` wins over `line`, `line` over `page`, `page` over `grid`,
 * and then the smaller position wins. With `bypass`, the box does not move and there are no
 * guides.
 */
export function solveSnap(
  box: DrawingSnapBox,
  targets: PageSnapTargets,
  thresholdPt: number,
  bypass = false
): DrawingSnapResult {
  const unchanged: DrawingSnapBox = {
    leftPt: box.leftPt,
    topPt: box.topPt,
    widthPt: box.widthPt,
    heightPt: box.heightPt,
  };
  if (bypass || !(thresholdPt >= 0)) return { box: unchanged, guides: [] };
  const snapX = solveAxis(box.leftPt, box.widthPt, targets.x, targets.gridX, thresholdPt);
  const snapY = solveAxis(box.topPt, box.heightPt, targets.y, targets.gridY, thresholdPt);
  const snapped: DrawingSnapBox = {
    leftPt: box.leftPt + (snapX?.offset ?? 0),
    topPt: box.topPt + (snapY?.offset ?? 0),
    widthPt: box.widthPt,
    heightPt: box.heightPt,
  };
  const guides: DrawingSnapGuide[] = [];
  if (snapX !== null) {
    guides.push(guideOf('x', snapX, snapped.topPt, snapped.topPt + snapped.heightPt));
  }
  if (snapY !== null) {
    guides.push(guideOf('y', snapY, snapped.leftPt, snapped.leftPt + snapped.widthPt));
  }
  return { box: snapped, guides };
}
