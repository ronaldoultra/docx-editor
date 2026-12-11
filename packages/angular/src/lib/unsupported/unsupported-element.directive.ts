import {
  DestroyRef,
  Directive,
  TemplateRef,
  ViewContainerRef,
  booleanAttribute,
  effect,
  inject,
  input,
  untracked,
  type InputSignal,
  type InputSignalWithTransform,
} from '@angular/core';
import {
  type UnsupportedElement,
  type UnsupportedElementLayout,
  type UnsupportedElementRule,
} from '@docx-editor.dev/core/editor';
import {
  UnsupportedElementPlaceholders,
  UnsupportedElementRegistry,
  type DocxUnsupportedElementContext,
} from './unsupported-element-registry';

/**
 * Your own content over the content that the editor cannot show, such as a chart or an
 * equation. Put the template inside `<docx-editor>` or inside a `docxEditorRoot`. It renders
 * once for each occurrence, and receives the occurrence as `element`.
 *
 * The first declaration that mounts and matches an occurrence wins it. A change of an input
 * keeps that priority. Omit `match` for a catch-all. A template that renders no element and
 * no text keeps what the editor shows. To build a preview DOCX in your content, use
 * `drawingPreviewDocx` from `@docx-editor.dev/core/editor`.
 *
 * `layout` uses points and sizes only content without a layout box of its own. Custom content
 * gets the occurrence's box (`element.bounds`): size it to 100% of the width and the height. A
 * click on a custom preview selects the drawing below it, to move, resize, or delete it. Links,
 * buttons, and form fields keep their usual behavior. Content can mount again when pagination
 * removes an occurrence.
 *
 * @example
 * ```html
 * <docx-editor [document]="bytes">
 *   <ng-template docxEditorUnsupportedElement [match]="isChart" let-element>
 *     <img [alt]="element.label" [src]="previewOf(element)" />
 *   </ng-template>
 * </docx-editor>
 * ```
 *
 * @public
 */
@Directive({ selector: 'ng-template[docxEditorUnsupportedElement]' })
export class DocxEditorUnsupportedElementDirective {
  /** Return `true` to replace an occurrence. Omit it to match every offered occurrence. */
  readonly match: InputSignal<((element: UnsupportedElement) => boolean) | undefined> = input<
    ((element: UnsupportedElement) => boolean) | undefined
  >(undefined);
  /** The box to reserve, in points, for content without a layout box of its own. */
  readonly layout: InputSignal<UnsupportedElementLayout | undefined> = input<
    UnsupportedElementLayout | undefined
  >(undefined);
  /**
   * Include partially rendered drawings (`support: 'partial'`). Defaults to `false`. It
   * excludes fully supported drawings, hidden drawings, drawings without a layout position, and
   * shapes with editable text. Partially rendered shapes without text stay eligible.
   */
  readonly includePartial: InputSignalWithTransform<boolean, unknown> = input(false, {
    transform: booleanAttribute,
  });

  /** Types the template context. */
  static ngTemplateContextGuard(
    _directive: DocxEditorUnsupportedElementDirective,
    context: unknown
  ): context is DocxUnsupportedElementContext {
    return true;
  }

  constructor() {
    const registry = inject(UnsupportedElementRegistry, { optional: true });
    if (!registry) {
      throw new Error(
        '[docx-editor] docxEditorUnsupportedElement must be inside <docx-editor> or docxEditorRoot.'
      );
    }
    const id = Symbol('unsupported-element-declaration');
    effect(() => {
      const match = this.match();
      const layout = this.layout();
      const rule: UnsupportedElementRule = {
        includePartial: this.includePartial(),
        ...(match ? { match } : {}),
        ...(layout ? { layout: { width: layout.width, height: layout.height } } : {}),
      };
      untracked(() => registry.register(id, rule));
    });
    const placeholders = new UnsupportedElementPlaceholders(
      inject(ViewContainerRef),
      inject(TemplateRef)
    );
    effect(() => {
      const hosts = registry.hosts(id);
      untracked(() => placeholders.sync(hosts));
    });
    inject(DestroyRef).onDestroy(() => {
      placeholders.clear();
      registry.unregister(id);
    });
  }
}
