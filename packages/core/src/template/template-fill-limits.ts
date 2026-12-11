// Fill limits, abort, and marker cleanup (design D8, `report-template-fill` requirements "Fill
// limits" and "Output cleanup").
//
// The template and the data are untrusted. Each limit has a default that a caller can lower,
// never raise. Fill counts the blocks and rows a list adds before it expands the list, so it
// refuses before it allocates.

import { contentControlPropertiesOf } from '../store/package/content-control-nodes.ts';
import { repeatingSectionItemsOf } from '../store/package/content-control-nodes.ts';
import type { OoxmlNode, OoxmlPart } from '../store/package/ooxml-tree.ts';
import { MAX_FILL_IMAGE_BYTES } from './template-fill-images.ts';
import { MAX_FILL_LIST_ELEMENTS } from './template-fill-list.ts';
import { MAX_TEMPLATE_MARKERS } from './template-markers.ts';
import { TEMPLATE_TAG_PREFIX } from './template-tag.ts';

/** Limits a caller can lower. A value above the default uses the default. */
export interface TemplateFillLimits {
  /** The most elements of one list. 10,000 by default. */
  readonly maxListElements?: number;
  /** The most blocks and table rows of the filled stories. 200,000 by default. */
  readonly maxBlocks?: number;
  /** The longest string value, in UTF-16 code units. 32,768 by default. */
  readonly maxStringLength?: number;
  /** The most markers of a template. 10,000 by default. */
  readonly maxMarkers?: number;
  /** The largest image, in bytes. 10 MB by default. */
  readonly maxImageBytes?: number;
}

export type ResolvedFillLimits = { readonly [Key in keyof TemplateFillLimits]-?: number };

/** The default limits. */
export const DEFAULT_FILL_LIMITS: ResolvedFillLimits = Object.freeze({
  maxListElements: MAX_FILL_LIST_ELEMENTS,
  maxBlocks: 200_000,
  maxStringLength: 32_768,
  maxMarkers: MAX_TEMPLATE_MARKERS,
  maxImageBytes: MAX_FILL_IMAGE_BYTES,
});

/** The limits of a fill: each caller value that is a lower non-negative integer, else the default. */
export function resolveFillLimits(limits: TemplateFillLimits = {}): ResolvedFillLimits {
  const lower = (key: keyof TemplateFillLimits): number => {
    const value = Object.getOwnPropertyDescriptor(limits, key)?.value;
    const fallback = DEFAULT_FILL_LIMITS[key];
    return Number.isSafeInteger(value) && value >= 0 && value < fallback ? value : fallback;
  };
  return Object.freeze({
    maxListElements: lower('maxListElements'),
    maxBlocks: lower('maxBlocks'),
    maxStringLength: lower('maxStringLength'),
    maxMarkers: lower('maxMarkers'),
    maxImageBytes: lower('maxImageBytes'),
  });
}

/** The error an aborted fill throws, as `exportPdf` throws for an aborted export. */
export class TemplateFillAbortError extends Error {
  readonly code = 'aborted';

  constructor() {
    super('The template fill was canceled.');
    this.name = 'AbortError';
  }
}

/** Throw `TemplateFillAbortError` when the signal is aborted. */
export function throwIfFillAborted(signal: AbortSignal | undefined): void {
  if (signal?.aborted) throw new TemplateFillAbortError();
}

/** The deepest nesting the reads below follow. */
const MAX_DEPTH = 256;

/** The paragraphs, tables, and table rows under some nodes. */
export function countBlocks(nodes: readonly OoxmlNode[], depth = 0): number {
  if (depth > MAX_DEPTH) return 0;
  let count = 0;
  for (const node of nodes) {
    if (node.kind === 'textValue') continue;
    if (node.kind === 'paragraph' || node.kind === 'table' || node.kind === 'tableRow') count += 1;
    count += countBlocks(node.children, depth + 1);
  }
  return count;
}

function isMarker(node: OoxmlNode): boolean {
  return (contentControlPropertiesOf(node).tag ?? '').startsWith(TEMPLATE_TAG_PREFIX);
}

/**
 * The ids of the controls that `markers: 'remove'` takes away, inner controls first: every
 * `dx:` control, and the items of a `dx:` repeating section, so no `w15` repeating section
 * stays in the output.
 *
 * The order is by nesting level, the deepest level first, and in document order inside one
 * level. A removal puts the content of its control into the parent, so the parent gets wider.
 * When the deepest controls go first, no later removal passes through a parent that an
 * earlier removal made wide. In document order, the controls of each date in a report passed
 * through the list content that the dates before them had made wide, and the cost grew with
 * the square of the report length.
 */
export function markerControlIds(part: OoxmlPart): readonly string[] {
  const levels: string[][] = [];
  const add = (id: string, level: number): void => {
    (levels[level] ??= []).push(id);
  };
  const walk = (node: OoxmlNode, depth: number, level: number): void => {
    if (node.kind === 'textValue' || depth > MAX_DEPTH) return;
    const marker = node.kind === 'contentControl' && isMarker(node);
    // A section's items sit one level inside the section, and their content one more.
    const inner = marker ? level + 2 : level;
    for (const child of node.children) walk(child, depth + 1, inner);
    if (!marker) return;
    for (const item of repeatingSectionItemsOf(node)) add(item.id, level + 1);
    add(node.id, level);
  };
  walk(part.root, 0, 0);
  const ids: string[] = [];
  for (let level = levels.length - 1; level >= 0; level -= 1) {
    for (const id of levels[level] ?? []) ids.push(id);
  }
  return ids;
}
