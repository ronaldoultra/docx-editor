// Image values for fill (`report-template-fill` requirement "Images").
//
// A `dx:image` value is an object with own `bytes` (a `Uint8Array`) and `contentType`
// (`image/png`, `image/jpeg`, or `image/gif`). Fill never fetches a URL: a string value is
// invalid. The store checks the signature and the header again before it commits, and the
// picture keeps the extent of the template picture, because only its media relationship moves.

import type { ImageDecodePort, SupportedImageMime } from '../store/package/image-resources.ts';
import { validateRasterHeader } from '../store/package/image-resources.ts';
import type { OoxmlNode } from '../store/package/ooxml-tree.ts';

/** The largest image fill writes, in bytes. */
export const MAX_FILL_IMAGE_BYTES = 10 * 1024 * 1024;

/** The deepest nesting the drawing search follows. */
const MAX_DEPTH = 64;

const FILL_IMAGE_TYPES: ReadonlySet<string> = new Set(['image/png', 'image/jpeg', 'image/gif']);

/** The result of reading an image value. */
export type FillImageRead =
  | { readonly ok: true; readonly bytes: Uint8Array; readonly mime: SupportedImageMime }
  | { readonly ok: false; readonly detail: string };

function ownValue(record: object, key: string): unknown {
  const descriptor = Object.getOwnPropertyDescriptor(record, key);
  return descriptor && 'value' in descriptor ? descriptor.value : undefined;
}

/** Read and check an image value. The bytes must start with the signature of the type. */
export function readFillImage(value: unknown, maxBytes = MAX_FILL_IMAGE_BYTES): FillImageRead {
  if (typeof value === 'string') return { ok: false, detail: 'url-or-string' };
  if (typeof value !== 'object' || value === null || Array.isArray(value)) {
    return { ok: false, detail: 'not-an-image-object' };
  }
  const contentType = ownValue(value, 'contentType');
  if (typeof contentType !== 'string' || !FILL_IMAGE_TYPES.has(contentType)) {
    return { ok: false, detail: 'content-type' };
  }
  const bytes = ownValue(value, 'bytes');
  if (!(bytes instanceof Uint8Array)) return { ok: false, detail: 'bytes-not-uint8array' };
  if (bytes.byteLength === 0 || bytes.byteLength > maxBytes) {
    return { ok: false, detail: `size-over-${maxBytes}` };
  }
  const mime = contentType as SupportedImageMime;
  if (!validateRasterHeader(bytes, mime)) return { ok: false, detail: 'signature' };
  return { ok: true, bytes, mime };
}

/**
 * A decode port that reads the size from the image header. Fill runs with no DOM and paints
 * nothing, so it needs no pixels: the store has already checked the signature and the header,
 * and the picture keeps the extent of the template.
 */
export const FILL_IMAGE_DECODE_PORT: ImageDecodePort = Object.freeze({
  async decode(bytes: Uint8Array, mime: SupportedImageMime) {
    const header = validateRasterHeader(bytes, mime);
    if (!header) throw new Error('invalid image header');
    return {
      pixelWidth: header.pixelWidth,
      pixelHeight: header.pixelHeight,
      dpiX: header.dpiX ?? 96,
      dpiY: header.dpiY ?? 96,
    };
  },
});

/** The id of the first `w:drawing` inside a picture control, or null. */
export function firstDrawingId(node: OoxmlNode, depth = 0): string | null {
  if (node.kind === 'textValue' || depth > MAX_DEPTH) return null;
  if (node.kind === 'drawing') return node.id;
  for (const child of node.children) {
    const found = firstDrawingId(child, depth + 1);
    if (found) return found;
  }
  return null;
}
