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
import { FILL_IMAGE_DECODE_PORT } from './template-fill-images.ts';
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
  /** True rejects on the first missing value or type mismatch, with no bytes. */
  readonly strict?: boolean;
  /** False leaves `{{ path }}` keyword text unchanged. On by default. */
  readonly keywords?: boolean;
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
 */
export async function fillTemplate(
  template: Uint8Array,
  data: unknown,
  options: FillTemplateOptions = {}
): Promise<FillTemplateResult> {
  const read = readOoxmlPackage(template);
  if (!read.ok) return reject({ code: 'invalid-template', detail: read.reason });
  const pkg = read.package;

  const validation = validateTemplatePackage(pkg, options.schema, {
    keywords: options.keywords !== false,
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

  const state: FillStoryState = {
    data,
    schema,
    locale: resolveTemplateLocale(options.locale, schema?.locale),
    strict: options.strict === true,
    keywords: options.keywords !== false,
    warnings: [],
    failure: null,
  };

  for (const story of templateStoryParts(store.currentPackage())) {
    const scope: StoryScope =
      story.story === 'body' ? { kind: 'body' } : { kind: 'headerFooter', rId: story.rId ?? '' };
    const resolved = store.resolveStory(scope);
    if (!resolved.ok) {
      return reject({ code: 'invalid-template', detail: `story-${resolved.reason}` });
    }
    const storyStore = resolved.store;
    const images: FillImageJob[] = [];
    const result = store.transact(scope, (context) => {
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
      if (!replaced.ok) {
        state.warnings.push({
          code: 'invalid-image',
          path: job.path.text,
          partName: story.part.name,
          detail: replaced.detail ?? replaced.reason,
        });
      }
    }
  }

  return Object.freeze({
    ok: true as const,
    bytes: writeOoxmlPackage(store.currentPackage()),
    warnings: Object.freeze(state.warnings.map((warning) => Object.freeze(warning))),
  });
}
