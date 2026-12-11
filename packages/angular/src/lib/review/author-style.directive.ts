import {
  DestroyRef,
  Directive,
  effect,
  inject,
  input,
  untracked,
  type InputSignal,
} from '@angular/core';
import type { RevisionAuthorStyle } from '@docx-editor.dev/core/editor';
import { RevisionStyleRegistry } from './revision-style-registry';

function injectRegistry(selector: string): RevisionStyleRegistry {
  const registry = inject(RevisionStyleRegistry, { optional: true });
  if (!registry) {
    throw new Error(`[docx-editor] ${selector} must be inside <docx-editor> or docxEditorRoot.`);
  }
  return registry;
}

/**
 * Color the tracked changes by their kind (insertion, deletion, format change), as in Word.
 * Put it inside `<docx-editor>` or inside a `docxEditorRoot`. Authors that a
 * `docx-editor-author-style` declares keep their own style. When the declaration leaves, the
 * engine colors the changes by author again.
 *
 * @example
 * ```html
 * <docx-editor [document]="bytes">
 *   <docx-editor-color-by-change-type />
 * </docx-editor>
 * ```
 *
 * @public
 */
@Directive({
  selector: 'docx-editor-color-by-change-type',
  host: { hidden: '' },
})
export class DocxEditorColorByChangeTypeDirective {
  constructor() {
    const registry = injectRegistry('docx-editor-color-by-change-type');
    const id = Symbol('revision-style-declaration');
    registry.registerScheme(id);
    inject(DestroyRef).onDestroy(() => registry.unregister(id));
  }
}

/**
 * The style of the tracked changes of one author, in the document and in the review chrome.
 * Put it inside `<docx-editor>` or inside a `docxEditorRoot`. The other authors keep the
 * author ramp, or the kind colors with `docx-editor-color-by-change-type`. When two
 * declarations name one author, the one that mounted last wins. An input change applies
 * without a new engine.
 *
 * @example
 * ```html
 * <docx-editor [document]="bytes">
 *   <docx-editor-author-style author="Ada Lovelace" color="var(--brand-ada)" />
 * </docx-editor>
 * ```
 *
 * @public
 */
@Directive({
  selector: 'docx-editor-author-style',
  host: { hidden: '' },
})
export class DocxEditorAuthorStyleDirective {
  /** The `w:author` string, exactly as the file carries it. */
  readonly author: InputSignal<string> = input.required<string>();
  /** The ink and decoration color of the changes, and the accent of the review chrome. */
  readonly color: InputSignal<string | undefined> = input<string | undefined>(undefined);
  /** The background behind the changes. */
  readonly background: InputSignal<string | undefined> = input<string | undefined>(undefined);
  /** The background of the change that holds the caret. */
  readonly activeBackground: InputSignal<string | undefined> = input<string | undefined>(undefined);
  /** Class names for each painted span of the changes. Keep the rules metric-safe. */
  readonly spanClassName: InputSignal<string | undefined> = input<string | undefined>(undefined);
  /** The avatar image of the author in the review chrome. */
  readonly avatarUrl: InputSignal<string | undefined> = input<string | undefined>(undefined);

  constructor() {
    const registry = injectRegistry('docx-editor-author-style');
    const id = Symbol('revision-style-declaration');
    effect(() => {
      const author = this.author();
      const color = this.color();
      const background = this.background();
      const activeBackground = this.activeBackground();
      const spanClassName = this.spanClassName();
      const avatarUrl = this.avatarUrl();
      const style: RevisionAuthorStyle = {
        ...(color !== undefined ? { color } : {}),
        ...(background !== undefined ? { background } : {}),
        ...(activeBackground !== undefined ? { activeBackground } : {}),
        ...(spanClassName !== undefined ? { spanClassName } : {}),
        ...(avatarUrl !== undefined ? { avatarUrl } : {}),
      };
      untracked(() => registry.register(id, author, style));
    });
    inject(DestroyRef).onDestroy(() => registry.unregister(id));
  }
}
