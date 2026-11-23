import {
  ChangeDetectionStrategy,
  booleanAttribute,
  Component,
  effect,
  input,
  signal,
  untracked,
  type Signal,
} from '@angular/core';
import type { InvalidTextFormFieldSession } from '@docx-editor.dev/core/editor';
import { DocxNativeDialogComponent } from '../dialog/native-dialog.component';
import type { DocxEditorTranslate } from '../root.directive';
import { injectFormControlLabel } from './form-control-label';

/**
 * The message for a value that a protected number or date text form field refuses. OK clears
 * the value, and the engine gives the focus back to the field. Escape keeps the value.
 *
 * The engine shows its own message when the `invalidTextFormField` popup entry is omitted. Give
 * this component, or your own, as the entry to render the message in Angular. With `preset`
 * set to `false`, your content replaces the packaged header, body, and footer.
 *
 * @example
 * ```ts
 * providers: [
 *   provideDocxEditorPopups({ invalidTextFormField: DocxEditorInvalidTextFormFieldDialogComponent }),
 * ]
 * ```
 *
 * @public
 */
@Component({
  selector: 'docx-editor-invalid-text-form-field-dialog',
  imports: [DocxNativeDialogComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  host: { style: 'display: contents' },
  template: `
    @if (!closed()) {
      <docx-native-dialog
        kind="invalidTextFormField"
        role="alertdialog"
        [label]="label()('textFormField.invalidTitle')"
        [restoreFocus]="false"
        [dismissOutside]="false"
        [sessionSignal]="session().signal"
        [className]="className()"
        [styles]="styles()"
        (dismiss)="acknowledge()"
        (dialogKeydown)="onKeydown($event)"
      >
        @if (preset()) {
          <header class="docx-dialog__header">
            <h2 class="docx-dialog__title">{{ label()('textFormField.invalidTitle') }}</h2>
          </header>
          <div class="docx-dialog__body">
            {{
              label()(
                session().type === 'number'
                  ? 'textFormField.invalidNumber'
                  : 'textFormField.invalidDate'
              )
            }}
          </div>
          <footer class="docx-dialog__footer">
            <button
              type="button"
              class="docx-dialog__button docx-dialog__button--primary"
              (click)="acknowledge()"
            >
              {{ label()('textFormField.apply') }}
            </button>
          </footer>
        }
        <ng-content />
      </docx-native-dialog>
    }
  `,
})
export class DocxEditorInvalidTextFormFieldDialogComponent {
  /** The engine's session for the refused value. */
  readonly session = input.required<InvalidTextFormFieldSession>();
  /** Classes for the dialog element. */
  readonly className = input<string | undefined>(undefined);
  /** Inline styles for the dialog element. */
  readonly styles = input<Readonly<Record<string, string>> | undefined>(undefined);

  /** Render the packaged header, body, and footer before the content. Defaults to `true`. */
  readonly preset = input(true, { transform: booleanAttribute });

  /** @internal */
  protected readonly label: Signal<DocxEditorTranslate> = injectFormControlLabel();
  /** @internal */
  protected readonly closed = signal(false);

  constructor() {
    effect((onCleanup) => {
      const session = this.session();
      untracked(() => {
        this.closed.set(session.signal.aborted);
        const abort = () => this.closed.set(true);
        session.signal.addEventListener('abort', abort, { once: true });
        onCleanup(() => session.signal.removeEventListener('abort', abort));
      });
    });
  }

  /** @internal */
  protected acknowledge(): void {
    untracked(this.session).acknowledge();
  }

  /** @internal */
  protected onKeydown(event: KeyboardEvent): void {
    if (event.key !== 'Enter' || event.isComposing) return;
    event.preventDefault();
    this.acknowledge();
  }
}
