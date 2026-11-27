// What `settings.xml` says about the DRAWING GRID (§17.15.1.43–§17.15.1.47).
//
// Word snaps floating objects to an invisible grid. Five settings describe it:
//
//   - `w:drawingGridHorizontalSpacing` and `w:drawingGridVerticalSpacing` (`ST_TwipsMeasure`):
//     the distance between two grid points on each axis.
//   - `w:doNotUseMarginsForDrawingGridOrigin` (`CT_OnOff`): when on, the grid starts at the page
//     edge plus the two explicit origins. When off, the grid starts at the margin box.
//   - `w:drawingGridHorizontalOrigin` and `w:drawingGridVerticalOrigin` (`ST_TwipsMeasure`):
//     the explicit origins, from the page edge.
//
// Every value is attacker-controlled. Only plain integer twips are read. A spacing that is not
// more than zero, or that is larger than the largest Word page side, gives no grid on its axis.
// The snap solver computes grid points by arithmetic, so no value here sets a loop count or an
// array size. Reading only: the editor never writes these settings.

import type { OoxmlElement, OoxmlNode } from './ooxml-tree.ts';
import {
  isSettingsElement,
  settingsAttributeValue,
  settingsChildNamed,
  settingsOnOff,
} from './settings-onoff.ts';

/** 22 in, the largest page side that Word accepts. A larger spacing or origin is dropped. */
const MAX_GRID_TWIPS = 31680;
const TWIPS_PER_POINT = 20;
/** At most six digits: a longer value is larger than `MAX_GRID_TWIPS` in all cases. */
const INTEGER_TWIPS = /^\d{1,6}$/;

/** The drawing grid of a document, in points. */
export interface DrawingGridSettings {
  /** The distance between two grid points on the x axis, or `null` for no grid on that axis. */
  readonly horizontalSpacingPt: number | null;
  /** The distance between two grid points on the y axis, or `null` for no grid on that axis. */
  readonly verticalSpacingPt: number | null;
  /** True when the grid starts at the margin box; false when it starts at the explicit origin. */
  readonly originAtMargins: boolean;
  /** The x origin from the left page edge. Used only when `originAtMargins` is false. */
  readonly horizontalOriginPt: number;
  /** The y origin from the top page edge. Used only when `originAtMargins` is false. */
  readonly verticalOriginPt: number;
}

/** The frozen "no drawing grid" value, for a document with no settings or no grid spacing. */
export const NO_DRAWING_GRID: DrawingGridSettings = Object.freeze({
  horizontalSpacingPt: null,
  verticalSpacingPt: null,
  originAtMargins: true,
  horizontalOriginPt: 0,
  verticalOriginPt: 0,
});

const cache = new WeakMap<OoxmlElement, DrawingGridSettings>();

/** The `w:val` of a settings child as integer twips in 0–`MAX_GRID_TWIPS`, or null. */
function twipsValue(root: OoxmlElement, localName: string): number | null {
  const element = settingsChildNamed(root, localName);
  if (element === null) return null;
  const raw = settingsAttributeValue(element, 'val');
  if (raw === undefined || !INTEGER_TWIPS.test(raw)) return null;
  const value = Number(raw);
  return value <= MAX_GRID_TWIPS ? value : null;
}

function spacingPt(root: OoxmlElement, localName: string): number | null {
  const value = twipsValue(root, localName);
  return value === null || value === 0 ? null : value / TWIPS_PER_POINT;
}

function originPt(root: OoxmlElement, localName: string): number {
  return (twipsValue(root, localName) ?? 0) / TWIPS_PER_POINT;
}

function readUncached(root: OoxmlElement): DrawingGridSettings {
  const horizontalSpacingPt = spacingPt(root, 'drawingGridHorizontalSpacing');
  const verticalSpacingPt = spacingPt(root, 'drawingGridVerticalSpacing');
  if (horizontalSpacingPt === null && verticalSpacingPt === null) return NO_DRAWING_GRID;
  const originAtMargins = !settingsOnOff(root, 'doNotUseMarginsForDrawingGridOrigin');
  return Object.freeze({
    horizontalSpacingPt,
    verticalSpacingPt,
    originAtMargins,
    horizontalOriginPt: originAtMargins ? 0 : originPt(root, 'drawingGridHorizontalOrigin'),
    verticalOriginPt: originAtMargins ? 0 : originPt(root, 'drawingGridVerticalOrigin'),
  });
}

/**
 * Read the drawing grid from a `settings.xml` root, or {@link NO_DRAWING_GRID} when it has
 * none. The result is cached by the identity of the root.
 */
export function readDrawingGrid(settingsRoot: OoxmlNode | null | undefined): DrawingGridSettings {
  if (!isSettingsElement(settingsRoot)) return NO_DRAWING_GRID;
  const cached = cache.get(settingsRoot);
  if (cached !== undefined) return cached;
  const settings = readUncached(settingsRoot);
  cache.set(settingsRoot, settings);
  return settings;
}
