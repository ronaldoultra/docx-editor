import {
  ChangeDetectionStrategy,
  Component,
  ViewEncapsulation,
  computed,
  input,
  signal,
  type InputSignal,
  type Signal,
} from '@angular/core';
import type { EditorSnapshot } from '@docx-editor.dev/core/contracts/editor';
import type { TFunction } from '@docx-editor.dev/core/i18n';
import { injectEditorState } from '../editor-state';
import { injectTranslation } from '../i18n';

const NONE: readonly string[] = [];
const selectFontSubstitutions = (snapshot: EditorSnapshot): readonly string[] =>
  snapshot.fontSubstitutions ?? NONE;

/**
 * The notice that the document names fonts that are not available, so the pages show
 * substitutes. It lists the fonts and has a Dismiss button. A dismissed notice shows again
 * only for a different set of substituted fonts. Without substitutions, it renders nothing.
 *
 * @example
 * ```html
 * <docx-editor-font-notice className="my-notice" />
 * ```
 *
 * @public
 */
@Component({
  selector: 'docx-editor-font-notice',
  changeDetection: ChangeDetectionStrategy.OnPush,
  encapsulation: ViewEncapsulation.None,
  host: { style: 'display: contents' },
  template: `
    @if (notice(); as shown) {
      <div [class]="noticeClass()" role="status" [style]="styles() ?? null">
        <span class="docx-font-notice__text">{{ shown.text }}</span>
        <button type="button" class="docx-font-notice__dismiss" (click)="dismiss(shown.key)">
          {{ shown.dismiss }}
        </button>
      </div>
    }
  `,
})
export class DocxEditorFontNoticeComponent {
  /** Extra classes for the notice. */
  readonly className: InputSignal<string | undefined> = input<string | undefined>(undefined);
  /** Inline styles for the notice. */
  readonly styles: InputSignal<Readonly<Record<string, string>> | undefined> = input<
    Readonly<Record<string, string>> | undefined
  >(undefined);
  /** Your own labels. Defaults to the active translations. */
  readonly t: InputSignal<TFunction | undefined> = input<TFunction | undefined>(undefined);

  private readonly ambient: Signal<TFunction> = injectTranslation().t;
  private readonly substitutions: Signal<readonly string[]> =
    injectEditorState(selectFontSubstitutions);
  private readonly dismissedKey = signal<string | null>(null);

  /** @internal */
  protected readonly notice: Signal<{ key: string; text: string; dismiss: string } | null> =
    computed(() => {
      const subs = this.substitutions();
      if (subs.length === 0) return null;
      const key = subs.join('\0');
      if (this.dismissedKey() === key) return null;
      const t = this.t() ?? this.ambient();
      const fonts = subs.join(', ');
      return {
        key,
        text: t('editor.fontSubstitutionNotice', { fonts }).replace('{fonts}', fonts),
        dismiss: t('common.dismiss'),
      };
    });

  /** @internal */
  protected readonly noticeClass: Signal<string> = computed(() => {
    const extra = this.className();
    return extra ? `docx-font-notice ${extra}` : 'docx-font-notice';
  });

  /** @internal */
  protected dismiss(key: string): void {
    this.dismissedKey.set(key);
  }
}
