// The check of picture bytes before an insert or a replace. The signature, the header, and the
// size limits are the same as at the package trust boundary. The bytes are read once and go to
// the engine as they are, without an object URL.

import {
  DEFAULT_IMAGE_RESOURCE_LIMITS,
  sniffImageMime,
  validateRasterHeader,
  type SupportedImageMime,
} from '@docx-editor.dev/core/editor';

const EMU_PER_POINT = 12_700;
const DEFAULT_DPI = 96;

/**
 * The result of {@link normalizeImageBytes}: the bytes and their size in points, or the
 * translation key of the reason for a refusal.
 *
 * @public
 */
export type NormalizedImagePayload =
  | {
      readonly ok: true;
      readonly bytes: Uint8Array;
      readonly mime: SupportedImageMime;
      readonly widthPoints: number;
      readonly heightPoints: number;
    }
  | {
      readonly ok: false;
      /** A translation key under `imageInsert.errors`. */
      readonly reasonKey: string;
    };

function isSupportedMime(mime: string): mime is SupportedImageMime {
  return mime === 'image/png' || mime === 'image/jpeg' || mime === 'image/gif';
}

function naturalPoints(
  pixelWidth: number,
  pixelHeight: number,
  dpiX: number,
  dpiY: number
): { readonly widthPoints: number; readonly heightPoints: number } {
  const widthPoints = (pixelWidth * 72) / dpiX;
  const heightPoints = (pixelHeight * 72) / dpiY;
  return {
    widthPoints: Math.max(1, Math.round(widthPoints * 100) / 100),
    heightPoints: Math.max(1, Math.round(heightPoints * 100) / 100),
  };
}

/**
 * Check raster bytes before an insert. The function reads the signature and the header, and
 * refuses a file over the size limits. It never allocates from a size that the file gives. A
 * PNG with a physical resolution gets the size that its resolution gives.
 *
 * @public
 */
export function normalizeImageBytes(bytes: Uint8Array): NormalizedImagePayload {
  const limits = DEFAULT_IMAGE_RESOURCE_LIMITS;
  if (bytes.byteLength === 0) return { ok: false, reasonKey: 'imageInsert.errors.emptyFile' };
  if (bytes.byteLength > limits.maxEncodedBytes) {
    return { ok: false, reasonKey: 'imageInsert.errors.oversize' };
  }
  const sniffed = sniffImageMime(bytes);
  if (!isSupportedMime(sniffed)) {
    if (sniffed === 'image/svg+xml' || sniffed === 'image/tiff') {
      return { ok: false, reasonKey: 'imageInsert.errors.unsupportedFormat' };
    }
    return { ok: false, reasonKey: 'imageInsert.errors.invalidSignature' };
  }
  const header = validateRasterHeader(bytes, sniffed);
  if (!header) return { ok: false, reasonKey: 'imageInsert.errors.invalidSignature' };
  const pixels = header.pixelWidth * header.pixelHeight;
  if (
    pixels > limits.maxPixels ||
    header.pixelWidth > limits.maxDimension ||
    header.pixelHeight > limits.maxDimension
  ) {
    return { ok: false, reasonKey: 'imageInsert.errors.oversize' };
  }
  const { widthPoints, heightPoints } = naturalPoints(
    header.pixelWidth,
    header.pixelHeight,
    header.dpiX ?? DEFAULT_DPI,
    header.dpiY ?? DEFAULT_DPI
  );
  return Object.freeze({ ok: true, bytes, mime: sniffed, widthPoints, heightPoints });
}

/** Convert EMU from the layout to points for the properties dialog. @public */
export function emuToPoints(emu: number): number {
  return Math.round((emu / EMU_PER_POINT) * 100) / 100;
}

/** Convert points from the properties dialog to EMU for engine commands. @public */
export function pointsToEmu(points: number): number {
  return Math.round(points * EMU_PER_POINT);
}
