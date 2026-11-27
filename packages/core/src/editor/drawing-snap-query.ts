// The `snapDrawingBox` query: clamps the host options, reads the page and the drawing grid, and
// runs the DOM-free solver. Targets are cached per page record and options. A layout pass that
// does not change a page returns the same record, so the cache follows the layout revision.

import type {
  DrawingSnapBox,
  DrawingSnapOptions,
  DrawingSnapResult,
  EditorDrawingSnapQueries,
} from '../contracts/drawing-snap.ts';
import type { PageRecord } from '../layout/semantic-records.ts';
import { solveSnap } from '../layout/snap-solve.ts';
import {
  clampSnapOptions,
  snapTargetsOfPage,
  type PageSnapTargets,
} from '../layout/snap-targets.ts';
import { readDrawingGrid, type DrawingGridSettings } from '../store/package/drawing-grid.ts';
import { settingsPartOf } from '../store/package/note-properties.ts';
import type { PaginatedSurface } from './paginated-surface-contract.ts';

/** Entries per page. A drag uses one; a few more cover a host that switches options. */
const MAX_ENTRIES_PER_PAGE = 8;

const targetCache = new WeakMap<PageRecord, Map<string, PageSnapTargets>>();

function cacheKey(
  options: DrawingSnapOptions,
  grid: DrawingGridSettings,
  excludeDrawingNodeId: string | undefined
): string {
  return JSON.stringify([
    options.lines,
    options.objects,
    options.page,
    options.drawingGrid ? grid : null,
    options.columnGrid,
    excludeDrawingNodeId ?? null,
  ]);
}

function cachedTargets(
  page: PageRecord,
  options: DrawingSnapOptions,
  grid: DrawingGridSettings,
  excludeDrawingNodeId: string | undefined
): PageSnapTargets {
  const key = cacheKey(options, grid, excludeDrawingNodeId);
  let entries = targetCache.get(page);
  const cached = entries?.get(key);
  if (cached !== undefined) return cached;
  const targets = snapTargetsOfPage(page, options, grid, excludeDrawingNodeId);
  if (entries === undefined) {
    entries = new Map();
    targetCache.set(page, entries);
  } else if (entries.size >= MAX_ENTRIES_PER_PAGE) {
    entries.clear();
  }
  entries.set(key, targets);
  return targets;
}

function copyBox(box: DrawingSnapBox): DrawingSnapBox {
  return { leftPt: box.leftPt, topPt: box.topPt, widthPt: box.widthPt, heightPt: box.heightPt };
}

function validBox(box: DrawingSnapBox): boolean {
  if (box === null || typeof box !== 'object') return false;
  return (
    Number.isFinite(box.leftPt) &&
    Number.isFinite(box.topPt) &&
    Number.isFinite(box.widthPt) &&
    Number.isFinite(box.heightPt) &&
    box.widthPt >= 0 &&
    box.heightPt >= 0
  );
}

/**
 * Answer `snapDrawingBox`. A missing surface, a page that is not laid out, or a box that is not
 * finite gives the input box with no guides.
 */
export function snapDrawingBoxOf(
  surface: PaginatedSurface | null,
  query: EditorDrawingSnapQueries['snapDrawingBox']
): DrawingSnapResult {
  const box = query.box;
  if (!validBox(box)) return { box, guides: [] };
  if (surface === null || query.options === null || typeof query.options !== 'object') {
    return { box: copyBox(box), guides: [] };
  }
  const options = clampSnapOptions(query.options);
  if (options.bypass) return { box: copyBox(box), guides: [] };
  const pages = surface.layout().pages;
  const page = Number.isInteger(query.pageIndex) ? pages[query.pageIndex] : undefined;
  if (page === undefined) return { box: copyBox(box), guides: [] };
  const grid = options.drawingGrid
    ? readDrawingGrid(settingsPartOf(surface.session.currentPackage())?.root)
    : readDrawingGrid(null);
  const exclude =
    typeof query.excludeDrawingNodeId === 'string' ? query.excludeDrawingNodeId : undefined;
  const targets = cachedTargets(page, options, grid, exclude);
  return solveSnap(box, targets, options.thresholdPt);
}
