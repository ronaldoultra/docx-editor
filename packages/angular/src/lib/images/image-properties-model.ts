// The draft of the image properties dialog and the one `setImageProperties` command that Apply
// sends. Only the fields that changed go into the command.

import type { SelectedImageState } from '@docx-editor.dev/core/contracts/editor';
import {
  positionInputFromPropertiesCommand,
  validateDrawingPositionInput,
  type DrawingPositionInput,
  type ImageWrapTarget,
} from '@docx-editor.dev/core/editor';
import { emuToPoints, pointsToEmu } from './normalize-image';

/**
 * The draft of the image properties dialog, as the user typed it. Sizes and offsets are in
 * points, and crop edges are percentages.
 *
 * @public
 */
export interface ImagePropertiesDialogFields {
  /** The width in points. */
  widthPoints: string;
  /** The height in points. */
  heightPoints: string;
  /** The crop of the left edge, in percent. */
  cropLeft: string;
  /** The crop of the top edge, in percent. */
  cropTop: string;
  /** The crop of the right edge, in percent. */
  cropRight: string;
  /** The crop of the bottom edge, in percent. */
  cropBottom: string;
  /** The alt text title. */
  title: string;
  /** The alt text description. */
  description: string;
  /** The link address. Empty removes the link. */
  hyperlink: string;
  /** The text wrap. */
  wrap: ImageWrapTarget;
  /** True when a typed width sets the height, and a typed height sets the width. */
  lockAspect: boolean;
  /** `'simple'` for a picture placed by its simple position, otherwise `'frame'`. */
  positionMode: 'frame' | 'simple';
  /** The horizontal offset in points. */
  horizontalPoints: string;
  /** The vertical offset in points. */
  verticalPoints: string;
  /** The frame that the horizontal offset is measured from. */
  relativeToH: DrawingPositionInput['relativeToH'];
  /** The frame that the vertical offset is measured from. */
  relativeToV: DrawingPositionInput['relativeToV'];
}

type PositionDraft = Pick<
  ImagePropertiesDialogFields,
  'positionMode' | 'horizontalPoints' | 'verticalPoints' | 'relativeToH' | 'relativeToV'
>;

interface PositionPayload {
  horizontalEmu?: number;
  verticalEmu?: number;
  relativeToH?: string;
  relativeToV?: string;
}

/** The `setImageProperties` command of the dialog. @internal */
export interface ImagePropertiesCommand extends PositionPayload {
  type: 'setImageProperties';
  drawingNodeId: string;
  expectedPackageRevision: number;
  selectionParagraphId: string;
  selectionOffset: number;
  widthEmu?: number;
  heightEmu?: number;
  title?: string;
  description?: string;
  hyperlink?: string | null;
  crop?: { left: number; top: number; right: number; bottom: number };
  wrap?: ImageWrapTarget;
}

/** Where the dialog opened: the picture, the caret, and the package revision. @internal */
export interface ImagePropertiesBasis {
  readonly image: SelectedImageState;
  readonly paragraphId: string;
  readonly offset: number;
  readonly packageRevision: number;
}

/** The result of Apply: a command, nothing to change, or the key of an error. @internal */
export type ImagePropertiesApply =
  | { readonly kind: 'command'; readonly command: ImagePropertiesCommand }
  | { readonly kind: 'unchanged' }
  | { readonly kind: 'error'; readonly key: string };

function positionDraftFrom(image: SelectedImageState): PositionDraft {
  const position = image.position;
  const points = (emu: number | undefined) => (emu !== undefined ? String(emuToPoints(emu)) : '');
  if (!position || image.kind !== 'anchored') {
    return {
      positionMode: 'frame',
      horizontalPoints: '',
      verticalPoints: '',
      relativeToH: 'page',
      relativeToV: 'line',
    };
  }
  return {
    positionMode: position.mode === 'simple' ? 'simple' : 'frame',
    horizontalPoints: points(position.horizontalEmu),
    verticalPoints: points(position.verticalEmu),
    relativeToH: position.mode === 'simple' ? 'page' : (position.relativeToH ?? 'page'),
    relativeToV: position.mode === 'simple' ? 'line' : (position.relativeToV ?? 'line'),
  };
}

/** The draft that the dialog starts from. @internal */
export function imagePropertiesDraft(image: SelectedImageState): ImagePropertiesDialogFields {
  return {
    widthPoints: String(emuToPoints(image.widthEmu)),
    heightPoints: String(emuToPoints(image.heightEmu)),
    cropLeft: String(image.crop.left),
    cropTop: String(image.crop.top),
    cropRight: String(image.crop.right),
    cropBottom: String(image.crop.bottom),
    title: image.title,
    description: image.description,
    hyperlink: image.hyperlink ?? '',
    wrap: image.wrap,
    lockAspect: image.locks.changeAspect,
    ...positionDraftFrom(image),
  };
}

/** A positive number of points, or `null`. @internal */
export function parsePoints(value: string): number | null {
  const parsed = Number(value);
  if (!Number.isFinite(parsed) || parsed <= 0) return null;
  return parsed;
}

function parsePercent(value: string): number | null {
  const parsed = Number(value);
  if (!Number.isFinite(parsed) || parsed < 0 || parsed > 100) return null;
  return parsed;
}

function parseSignedOffset(value: string): number | null {
  if (value.trim() === '') return null;
  const parsed = Number(value);
  if (!Number.isFinite(parsed)) return null;
  const emu = pointsToEmu(parsed);
  return Number.isInteger(emu) ? emu : null;
}

function positionChanged(draft: PositionDraft, basis: SelectedImageState): boolean {
  const initial = positionDraftFrom(basis);
  return (
    draft.horizontalPoints !== initial.horizontalPoints ||
    draft.verticalPoints !== initial.verticalPoints ||
    draft.relativeToH !== initial.relativeToH ||
    draft.relativeToV !== initial.relativeToV
  );
}

function positionPayload(draft: PositionDraft, basis: SelectedImageState): PositionPayload | null {
  const initial = positionDraftFrom(basis);
  const horizontalChanged = draft.horizontalPoints !== initial.horizontalPoints;
  const verticalChanged = draft.verticalPoints !== initial.verticalPoints;
  const horizontalEmu = horizontalChanged
    ? parseSignedOffset(draft.horizontalPoints)
    : basis.position?.horizontalEmu;
  const verticalEmu = verticalChanged
    ? parseSignedOffset(draft.verticalPoints)
    : basis.position?.verticalEmu;
  if (horizontalChanged && horizontalEmu === null) return null;
  if (verticalChanged && verticalEmu === null) return null;
  if (draft.positionMode === 'simple' || basis.position?.mode === 'simple') {
    if (typeof horizontalEmu !== 'number' || typeof verticalEmu !== 'number') return null;
    return { horizontalEmu, verticalEmu };
  }
  const offsetChanged = horizontalChanged || verticalChanged;
  return {
    ...(typeof horizontalEmu === 'number' ? { horizontalEmu } : {}),
    ...(typeof verticalEmu === 'number' ? { verticalEmu } : {}),
    ...(offsetChanged || draft.relativeToH !== initial.relativeToH
      ? { relativeToH: draft.relativeToH }
      : {}),
    ...(offsetChanged || draft.relativeToV !== initial.relativeToV
      ? { relativeToV: draft.relativeToV }
      : {}),
  };
}

/** Build the command of Apply from the draft and the basis. @internal */
export function imagePropertiesApply(
  draft: ImagePropertiesDialogFields,
  basis: ImagePropertiesBasis
): ImagePropertiesApply {
  const image = basis.image;
  const command: ImagePropertiesCommand = {
    type: 'setImageProperties',
    drawingNodeId: image.id,
    expectedPackageRevision: basis.packageRevision,
    selectionParagraphId: basis.paragraphId,
    selectionOffset: basis.offset,
  };
  if (image.canResize !== false) {
    const width = parsePoints(draft.widthPoints);
    const height = parsePoints(draft.heightPoints);
    if (width === null || height === null) {
      return { kind: 'error', key: 'imageProperties.errors.invalidDimensions' };
    }
    const widthEmu = pointsToEmu(width);
    const heightEmu = pointsToEmu(height);
    if (widthEmu !== image.widthEmu) command.widthEmu = widthEmu;
    if (heightEmu !== image.heightEmu) command.heightEmu = heightEmu;
  }
  if (image.canCrop) {
    const left = parsePercent(draft.cropLeft);
    const top = parsePercent(draft.cropTop);
    const right = parsePercent(draft.cropRight);
    const bottom = parsePercent(draft.cropBottom);
    if (left === null || top === null || right === null || bottom === null) {
      return { kind: 'error', key: 'imageProperties.errors.invalidCrop' };
    }
    const crop = image.crop;
    if (left !== crop.left || top !== crop.top || right !== crop.right || bottom !== crop.bottom) {
      command.crop = { left, top, right, bottom };
    }
  }
  if (draft.title !== image.title) command.title = draft.title;
  if (draft.description !== image.description) command.description = draft.description;
  const hyperlink = draft.hyperlink.trim();
  if (hyperlink !== (image.hyperlink ?? ''))
    command.hyperlink = hyperlink === '' ? null : hyperlink;
  if (image.canChangeWrap && draft.wrap !== image.wrap) command.wrap = draft.wrap;
  if (image.kind === 'anchored' && image.canMove && positionChanged(draft, image)) {
    const payload = positionPayload(draft, image);
    if (
      !payload ||
      !validateDrawingPositionInput(positionInputFromPropertiesCommand(payload, image))
    ) {
      return { kind: 'error', key: 'imageProperties.errors.invalidPosition' };
    }
    Object.assign(command, payload);
  }
  const { type: _type, drawingNodeId: _id, expectedPackageRevision: _revision, ...rest } = command;
  const { selectionParagraphId: _paragraph, selectionOffset: _offset, ...changes } = rest;
  return Object.values(changes).some((value) => value !== undefined)
    ? { kind: 'command', command }
    : { kind: 'unchanged' };
}

/** The width for a typed height, or the height for a typed width, with the aspect locked. */
export function lockedSize(value: number, ratio: number, from: 'width' | 'height'): string {
  const size = from === 'width' ? value / ratio : value * ratio;
  return String(Math.round(size * 100) / 100);
}
