// The client brand of one root: the active brand, the open-time apply, the `applyBrand` command
// when the active brand changes, and the brand list of the `design.brand` control.
//
// The open-time apply runs on the bytes before the engine opens them (`brandDocumentBytes`),
// so it is not an undo step and emits no `change`. A later change of the active brand runs the
// `applyBrand` command, which is one undo step.

import {
  Injectable,
  NgZone,
  computed,
  effect,
  inject,
  linkedSignal,
  signal,
  untracked,
  type Signal,
} from '@angular/core';
import type { DocumentSource, DocxBrand, ExecResult } from '@docx-editor.dev/core/contracts/editor';
import {
  blankDocumentBytes,
  brandDocumentBytes,
  defineFontResolver,
  isFontResolver,
  composeFontOrigins,
  type DocxEditorInstance,
} from '@docx-editor.dev/core/editor';
import { DocxEditorContext } from '../context';
import type { DocxEditorFonts } from '../root.directive';
import { initialBrandId, type DocxEditorBrandOptions } from './brand-options';

/**
 * What `brandApply` emits: the id of the brand, or `null` for **None**, and the engine result.
 *
 * @public
 */
export type DocxBrandApplyEvent = ExecResult & { readonly id: string | null };

/** The outputs that the root connects. @internal */
export interface DocxBrandOutputs {
  readonly apply: (event: DocxBrandApplyEvent) => void;
  readonly activeChange: (id: string | null) => void;
}

function isArrayBuffer(value: unknown): value is ArrayBuffer {
  return Object.prototype.toString.call(value) === '[object ArrayBuffer]';
}

/** The bytes of a source that `brandDocumentBytes` can read, or null. */
function sourceBytes(source: DocumentSource): Uint8Array | null {
  if (source === 'blank') return blankDocumentBytes();
  if (ArrayBuffer.isView(source)) return source as Uint8Array;
  if (isArrayBuffer(source)) return new Uint8Array(source);
  return null;
}

/** Merge the font sources of a brand into the `fonts` input. The brand faces come first. */
export function mergeBrandFonts(
  fonts: DocxEditorFonts | undefined,
  brand: DocxBrand | null
): DocxEditorFonts | undefined {
  const sources = brand?.fonts.sources ?? [];
  if (sources.length === 0) return fonts;
  if (fonts === undefined) return { sources };
  if (typeof fonts === 'function') {
    const host = isFontResolver(fonts) ? fonts : defineFontResolver(fonts);
    return defineFontResolver((request) => composeFontOrigins([{ sources }, host], request));
  }
  return { ...fonts, sources: [...sources, ...(fonts.sources ?? [])] };
}

/**
 * The client brand of one root. The root gives it the `brand` input and connects its outputs.
 *
 * @internal
 */
@Injectable()
export class DocxBrandState {
  private readonly context = inject(DocxEditorContext);
  private readonly zone = inject(NgZone);
  private readonly source = signal<() => DocxEditorBrandOptions | null>(() => null);
  private outputs: DocxBrandOutputs | null = null;
  /** The brand id that the open document last received, from the open-time apply or a command. */
  private lastApplied: string | null = null;

  /** The `brand` options, or `null` while the brand is off. */
  readonly options: Signal<DocxEditorBrandOptions | null> = computed(() => this.source()());

  private readonly initial = computed(() => initialBrandId(this.options()));
  /** The choice of an uncontrolled brand. It resets when the initial id changes. */
  private readonly chosen = linkedSignal(() => this.initial());

  /** The id of the active brand, or `null`. */
  readonly activeId: Signal<string | null> = computed(() => {
    const options = this.options();
    if (!options) return null;
    return options.active !== undefined ? options.active : this.chosen();
  });

  /** The active brand, or `null`. */
  readonly activeBrand: Signal<DocxBrand | null> = computed(() => {
    const id = this.activeId();
    return this.options()?.brands.find((brand) => brand.id === id) ?? null;
  });

  /** Whether the toolbar shows the brand control: `picker` and two or more brands. */
  readonly pickerShown: Signal<boolean> = computed(() => {
    const options = this.options();
    return options?.picker === true && options.brands.length >= 2;
  });

  constructor() {
    // The brand list of the `design.brand` control.
    effect((onCleanup) => {
      const editor = this.context.editor();
      const brands = this.options()?.brands;
      if (!editor || !brands || brands.length === 0) return;
      onCleanup(this.zone.runOutsideAngular(() => editor.setBrandChrome({ brands })));
    });
    // A change of the active brand on the open document.
    effect(() => {
      const id = this.activeId();
      const editor = this.context.editor();
      if (!editor) return;
      untracked(() => {
        if (id === this.lastApplied) return;
        this.lastApplied = id;
        if ((this.options()?.apply ?? 'blank') === 'manual') return;
        this.run(editor, id);
      });
    });
  }

  /** Read the root options from `read`. */
  use(read: () => DocxEditorBrandOptions | null): void {
    this.source.set(read);
  }

  /** Connect the root outputs. */
  connect(outputs: DocxBrandOutputs): void {
    this.outputs = outputs;
  }

  /**
   * The document to open: the source with the active brand applied by the policy. Call it
   * without tracking. A source that is not bytes opens as it is.
   */
  prepare(source: DocumentSource | null | undefined): DocumentSource | null | undefined {
    const brand = this.activeBrand();
    this.lastApplied = this.activeId();
    const policy = this.options()?.apply ?? 'blank';
    if (!brand || policy === 'manual' || source === null || source === undefined) return source;
    const bytes = sourceBytes(source);
    if (!bytes) return source;
    const result = brandDocumentBytes(bytes, brand, policy);
    if (result.ok) return result.applied ? result.bytes : source;
    // The prepare runs inside a computed, so the output emits after it.
    const event: DocxBrandApplyEvent = { ...result, id: brand.id };
    queueMicrotask(() => this.zone.run(() => this.outputs?.apply(event)));
    return source;
  }

  /** Apply the brand with `id`, or no brand for `null`, as one undo step, and emit `brandApply`. */
  apply(id: string | null): ExecResult {
    const editor = this.context.editor();
    const result: ExecResult = editor
      ? this.run(editor, id)
      : { ok: false, code: 'notFound', reason: 'no editor is mounted' };
    if (result.ok) {
      this.lastApplied = id;
      if (this.options()?.active === undefined) this.chosen.set(id);
    }
    if (!editor) this.emitApply(id, result);
    return result;
  }

  /**
   * A choice in the brand control. An uncontrolled brand applies it. A controlled brand only
   * emits it, except a choice of the active brand, which applies at once.
   */
  choose(id: string | null): ExecResult | null {
    const options = this.options();
    if (!options) return null;
    if (options.active !== undefined && id !== options.active) {
      this.emitActiveChange(id);
      return null;
    }
    // A choice of the active brand applies it now: after an undo, the document can differ from
    // the active brand, and the host value does not change, so no apply would follow.
    const result = this.apply(id);
    if (result.ok) this.emitActiveChange(id);
    return result;
  }

  /** Run `applyBrand` with the brand of `id`, and emit `brandApply`. */
  private run(editor: DocxEditorInstance, id: string | null): ExecResult {
    const brand = id === null ? null : this.options()?.brands.find((item) => item.id === id);
    const result: ExecResult =
      brand === undefined
        ? { ok: false, code: 'notFound', reason: `no brand with the id '${id}'` }
        : this.zone.runOutsideAngular(() => editor.exec({ type: 'applyBrand', brand }));
    this.emitApply(id, result);
    return result;
  }

  private emitApply(id: string | null, result: ExecResult): void {
    const event: DocxBrandApplyEvent = { ...result, id };
    this.zone.run(() => this.outputs?.apply(event));
  }

  private emitActiveChange(id: string | null): void {
    this.zone.run(() => {
      this.outputs?.activeChange(id);
      this.options()?.onActiveChange?.(id);
    });
  }
}
