import {
  ChangeDetectionStrategy,
  Component,
  booleanAttribute,
  input,
  output,
  type Signal,
} from '@angular/core';
import type { TFunction } from '@docx-editor.dev/core/i18n';
import { DocxNativeDialogComponent } from '../dialog/native-dialog.component';
import { injectTranslation } from '../i18n';

/**
 * Why a picture could not be inserted: an editor dialog, never a browser alert. The picture
 * insert renders it for each refusal. Replace it with the `imageInsertError` popup registry
 * entry, which gets the inputs `message` and `closeHandler`, or give `false` there to show
 * nothing. With `preset` set to `false`, your content replaces the packaged header, message,
 * and button.
 *
 * @example
 * ```html
 * <docx-editor-image-insert-error-dialog [message]="reason" (closed)="reason = null" />
 * ```
 *
 * @public
 */
@Component({
  selector: 'docx-editor-image-insert-error-dialog',
  imports: [DocxNativeDialogComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  host: { style: 'display: contents' },
  template: `
    <docx-native-dialog
      kind="imageInsertError"
      role="alertdialog"
      [label]="t()('imageInsert.errors.title')"
      [className]="className()"
      [styles]="styles()"
      (dismiss)="close()"
      (dialogKeydown)="onKeydown($event)"
    >
      @if (preset()) {
        <header class="docx-dialog__header">
          <h2 class="docx-dialog__title">{{ t()('imageInsert.errors.title') }}</h2>
        </header>
        <div class="docx-dialog__body" data-docx-part="message">{{ message() }}</div>
        <footer class="docx-dialog__footer">
          <button
            type="button"
            class="docx-dialog__button docx-dialog__button--primary"
            (click)="close()"
          >
            {{ t()('common.close') }}
          </button>
        </footer>
      }
      <ng-content />
    </docx-native-dialog>
  `,
})
export class DocxEditorImageInsertErrorDialogComponent {
  /** The translated reason for the refusal. */
  readonly message = input.required<string>();
  /** Called on Close, Enter, and Escape, beside the `closed` output. */
  readonly closeHandler = input<(() => void) | undefined>(undefined);
  /** Classes for the dialog element. */
  readonly className = input<string | undefined>(undefined);
  /** Inline styles for the dialog element. */
  readonly styles = input<Readonly<Record<string, string>> | undefined>(undefined);
  /** Render the packaged header, message, and button before the content. Defaults to `true`. */
  readonly preset = input(true, { transform: booleanAttribute });

  /** Emits when the dialog asks to close. */
  readonly closed = output<void>();

  /** @internal */
  protected readonly t: Signal<TFunction> = injectTranslation().t;

  /** @internal */
  protected close(): void {
    this.closed.emit();
    this.closeHandler()?.();
  }

  /** @internal */
  protected onKeydown(event: KeyboardEvent): void {
    if (event.key !== 'Enter' || event.isComposing) return;
    event.preventDefault();
    this.close();
  }
}
