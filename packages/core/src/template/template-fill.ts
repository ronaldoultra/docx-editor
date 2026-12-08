// `fillTemplate` (`report-template-fill`, design D4).
//
// Fill opens a private `TreePackageStore` over the template, runs one transaction per story
// (the body, then each header and footer), and writes the package. Every change is a tree op,
// so the op validator and the lock checks see every write. The template bytes are never
// changed: the reader copies what it keeps.
//
// The walk of a story is in `template-fill-story.ts`. This file reads the inputs, runs the
// validation that `validateTemplate` runs (design D7), and turns the outcome into a result.

import { readOoxmlPackage } from '../store/package/ooxml-package.ts';
import { writeOoxmlPackage } from '../store/package/ooxml-package.ts';
import { normalizeParagraphIdentity } from '../store/package/para-id.ts';
import { TreePackageStore, type StoryScope } from '../store/store/tree-package-store.ts';
import { transactionStoryPart } from '../store/store/tree-store.ts';
import { resolveTemplateLocale } from './template-format.ts';
import { templateStoryParts } from './template-markers.ts';
import { readTemplateSchema, type TemplateSchema } from './template-schema.ts';
import { issuedAtText, resolveIssuedAt } from './template-system-fields.ts';
import {
  contentControlPropertiesOf,
  lockForbidsEdit,
  lockForbidsRemoval,
  type ContentControlLock,
} from '../store/package/content-control-nodes.ts';
import { findNode } from '../store/package/ooxml-edit.ts';
import type { OoxmlPart } from '../store/package/ooxml-tree.ts';
import type { TreeDocOp } from '../store/store/tree-op-types.ts';
import { FILL_IMAGE_DECODE_PORT } from './template-fill-images.ts';
import { withUniqueFillDrawingIds } from './template-fill-drawing-ids.ts';
import {
  markerControlIds,
  resolveFillLimits,
  throwIfFillAborted,
  type TemplateFillLimits,
} from './template-fill-limits.ts';
import {
  fillStory,
  type FillImageJob,
  type FillStoryState,
  type TemplateFillRejection,
  type TemplateFillWarning,
} from './template-fill-story.ts';
import { validateTemplatePackage, type TemplateProblem } from './template-validate.ts';

export type {
  TemplateFillRejection,
  TemplateFillRejectionCode,
  TemplateFillWarning,
  TemplateFillWarningCode,
} from './template-fill-story.ts';

/** Options of `fillTemplate`. */
export interface FillTemplateOptions {
  /** The template schema, as parsed JSON. Optional: a field with no schema entry is text. */
  readonly schema?: unknown;
  /** The locale of formatted values. Else the schema locale, else `pt-BR`. */
  readonly locale?: string;
  /**
   * The issue time that every `dx:sys:now` shows: an ISO 8601 local date and time, such as
   * `2026-12-04T13:22:00`. Else the local date and time of the machine when the fill starts. A
   * value that is not a date and time gives the rejection `invalid-option`.
   */
  readonly issuedAt?: string;
  /** True rejects on the first missing value or type mismatch, with no bytes. */
  readonly strict?: boolean;
  /** False leaves `{{ path }}` keyword text unchanged. On by default. */
  readonly keywords?: boolean;
  /**
   * `'remove'` (the default) takes every `dx:` control out of the output and keeps its filled
   * content. `'keep'` keeps the controls and their tags. Other controls stay in both modes.
   */
  readonly markers?: 'remove' | 'keep';
  /** Lower limits. A value above a default uses the default. */
  readonly limits?: TemplateFillLimits;
  /** Aborts the fill: it throws `TemplateFillAbortError` and returns no bytes. */
  readonly signal?: AbortSignal;
}

/** The result of `fillTemplate`. */
export type FillTemplateResult =
  | {
      readonly ok: true;
      readonly bytes: Uint8Array;
      readonly warnings: readonly TemplateFillWarning[];
    }
  | ({ readonly ok: false } & TemplateFillRejection & {
        /** The `error` problems of an invalid template. */
        readonly problems?: readonly TemplateProblem[];
      });

/**
 * Take every `dx:` control out of one story and keep its content, inner controls first. A
 * control whose lock forbids its removal is unlocked first: it is going anyway.
 */
function removeMarkerControls(
  store: TreePackageStore,
  scope: StoryScope
): { readonly ok: true } | { readonly ok: false; readonly detail: string } {
  const part = store.partFor(scope);
  if (!part) return { ok: false, detail: 'no-story-part' };
  const ids = markerControlIds(part);
  if (ids.length === 0) return { ok: true };
  const result = store.transact(scope, (context) => {
    for (const controlId of ids) {
      const control = findNode(part, controlId);
      if (control && lockForbidsRemoval(contentControlPropertiesOf(control).lock)) {
        context.apply({ op: 'setContentControlProperties', controlId, lock: 'unlocked' });
      }
      context.apply({ op: 'removeContentControl', controlId, keepContent: true });
    }
  });
  return result.ok ? { ok: true } : { ok: false, detail: `markers-${result.reason}` };
}

/**
 * Take the content lock off every `dx:` control of one story, in the fill transaction. The
 * designer locks the content of a field so that typing cannot change it, but fill writes the
 * value and copies list items. A removal lock stays.
 */
function unlockMarkerContent(part: OoxmlPart, apply: (op: TreeDocOp) => boolean): void {
  for (const controlId of markerControlIds(part)) {
    const control = findNode(part, controlId);
    if (!control) continue;
    const lock = contentControlPropertiesOf(control).lock;
    if (!lockForbidsEdit(lock)) continue;
    const next: ContentControlLock = lock === 'sdtContentLocked' ? 'sdtLocked' : 'unlocked';
    apply({ op: 'setContentControlProperties', controlId, lock: next });
  }
}

function reject(
  rejection: TemplateFillRejection,
  problems?: readonly TemplateProblem[]
): FillTemplateResult {
  return Object.freeze({
    ok: false as const,
    ...rejection,
    ...(problems ? { problems } : {}),
  });
}

/**
 * Fill a report template with a data object. Returns the filled DOCX bytes and the warnings,
 * or a typed rejection. Runs without a DOM, in a browser, a Web Worker, or Node.js.
 *
 * An aborted `signal` makes the returned promise reject with `TemplateFillAbortError`. Fill
 * checks the signal before each story, at each node of the walk, and after each image.
 */
export async function fillTemplate(
  template: Uint8Array,
  data: unknown,
  options: FillTemplateOptions = {}
): Promise<FillTemplateResult> {
  const { signal } = options;
  throwIfFillAborted(signal);
  const limits = resolveFillLimits(options.limits);
  // One read of the clock for the whole fill, so every `dx:sys:now` shows the same value.
  const issuedAt = resolveIssuedAt(options.issuedAt);
  if (!issuedAt) return reject({ code: 'invalid-option', detail: 'issuedAt' });
  const read = readOoxmlPackage(template);
  if (!read.ok) return reject({ code: 'invalid-template', detail: read.reason });
  const pkg = read.package;

  const validation = validateTemplatePackage(pkg, options.schema, {
    keywords: options.keywords !== false,
    maxMarkers: limits.maxMarkers,
  });
  const errors = validation.problems.filter((problem) => problem.severity === 'error');
  if (errors.length > 0) {
    return reject({ code: 'invalid-template', detail: errors[0]!.code }, errors);
  }
  const schema: TemplateSchema | null =
    options.schema === undefined ? null : readTemplateSchema(options.schema).schema;

  const main = pkg.parts.get(pkg.mainDocumentPart);
  if (!main) return reject({ code: 'invalid-template', detail: 'no-main-document-part' });
  const store = new TreePackageStore(pkg, normalizeParagraphIdentity(main), { historyLimit: 1 });

  const locale = resolveTemplateLocale(options.locale, schema?.locale);
  const state: FillStoryState = {
    data,
    schema,
    locale,
    issuedAt: issuedAtText(issuedAt, schema, locale),
    strict: options.strict === true,
    keywords: options.keywords !== false,
    limits,
    signal,
    blocks: 0,
    warnings: [],
    failure: null,
  };
  const removeMarkers = options.markers !== 'keep';
  const filledParts: string[] = [];

  for (const story of templateStoryParts(store.currentPackage())) {
    filledParts.push(story.part.name);
    const scope: StoryScope =
      story.story === 'body' ? { kind: 'body' } : { kind: 'headerFooter', rId: story.rId ?? '' };
    throwIfFillAborted(signal);
    const resolved = store.resolveStory(scope);
    if (!resolved.ok) {
      return reject({ code: 'invalid-template', detail: `story-${resolved.reason}` });
    }
    const storyStore = resolved.store;
    const images: FillImageJob[] = [];
    const result = store.transact(scope, (context) => {
      unlockMarkerContent(story.part, (op) => context.apply(op));
      fillStory(state, {
        partName: story.part.name,
        apply: (op) => context.apply(op),
        image: (job) => images.push(job),
        part: () => transactionStoryPart(storyStore),
      });
    });
    if (state.failure) return reject(state.failure);
    if (!result.ok) {
      return reject({
        code: 'fill-failed',
        detail: `${result.reason}${result.detail ? `:${result.detail.slice(0, 200)}` : ''}`,
      });
    }
    // Pictures change through `replaceImage`, one package unit each, after the story ops.
    for (const job of images) {
      const replaced = await store.replaceImage(
        scope,
        job.drawingNodeId,
        job.bytes,
        job.mime,
        FILL_IMAGE_DECODE_PORT,
        { expectedPackageRevision: store.packageRevision }
      );
      throwIfFillAborted(signal);
      if (!replaced.ok) {
        state.warnings.push({
          code: 'invalid-image',
          path: job.path.text,
          partName: story.part.name,
          detail: replaced.detail ?? replaced.reason,
        });
      }
    }
    if (removeMarkers) {
      const removed = removeMarkerControls(store, scope);
      if (!removed.ok) {
        return reject({ code: 'fill-failed', partName: story.part.name, detail: removed.detail });
      }
    }
  }

  // List copies cloned their drawings with the ids of the prototype (design D2).
  const filled = withUniqueFillDrawingIds(store.currentPackage(), filledParts);
  if (!filled) return reject({ code: 'fill-failed', detail: 'drawing-ids' });

  return Object.freeze({
    ok: true as const,
    bytes: writeOoxmlPackage(filled),
    warnings: Object.freeze(state.warnings.map((warning) => Object.freeze(warning))),
  });
}
