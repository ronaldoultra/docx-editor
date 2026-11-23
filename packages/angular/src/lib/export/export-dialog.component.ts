import { ChangeDetectionStrategy, Component, computed, input, type Signal } from '@angular/core';
import type { ChromeExportFormat } from '@docx-editor.dev/core/editor';
import { DocxNativeDialogComponent } from '../dialog/native-dialog.component';
import { DocxEditorDialogBase } from '../dialog/packaged-dialog';

/**
 * The progress and error dialog of File > Export. The menu bar renders it while a conversion
 * runs and after a conversion fails. Closing it does not cancel the conversion.
 *
 * Give your own component as the `export` popup entry to replace it. The editor sets the inputs
 * `open`, `format`, `pending`, `error`, and `closeHandler` on that component. Your component
 * can render this dialog with `[preset]="false"` and its own content, and keep the modal and
 * focus behavior.
 *
 * @example
 * ```html
 * <docx-editor-export-dialog
 *   [format]="format"
 *   [pending]="pending"
 *   [error]="error"
 *   [closeHandler]="closeHandler"
 *   [preset]="false"
 * >
 *   <p>{{ error || 'Exporting' }}</p>
 * </docx-editor-export-dialog>
 * ```
 *
 * @public
 */
@Component({
  selector: 'docx-editor-export-dialog',
  imports: [DocxNativeDialogComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  host: { style: 'display: contents' },
  template: `
    @if (open()) {
      <docx-native-dialog
        kind="export"
        [role]="error() ? 'alertdialog' : 'dialog'"
        [label]="title()"
        [dismissOutside]="false"
        [className]="classes()"
        [styles]="styles()"
        (dismiss)="close()"
      >
        @if (preset()) {
          <header class="docx-dialog__header">
            @if (pending()) {
              <div class="docx-export-dialog__progress" aria-hidden="true">
                <span class="docx-export-dialog__spinner"></span>
              </div>
            }
            <h2 class="docx-dialog__title">{{ title() }}</h2>
          </header>
          <div class="docx-dialog__body">
            <p class="docx-export-dialog__message" [attr.role]="error() ? 'alert' : 'status'">
              {{ error() || label('toolbar.exportDownloadHint') }}
            </p>
          </div>
          <footer class="docx-dialog__footer">
            <button type="button" class="docx-dialog__button" (click)="close()">
              {{ label(error() ? 'common.close' : 'toolbar.exportContinueEditing') }}
            </button>
          </footer>
        }
        <ng-content />
      </docx-native-dialog>
    }
  `,
})
export class DocxEditorExportDialogComponent extends DocxEditorDialogBase {
  /** The format that File > Export converts to. */
  readonly format = input<ChromeExportFormat>('pdf');
  /** True while the conversion runs. */
  readonly pending = input(false);
  /** The translated failure text, or an empty string while the conversion runs. */
  readonly error = input('');

  /** @internal */
  protected readonly title: Signal<string> = computed(() => {
    const pdf = this.format() === 'pdf';
    if (this.error()) {
      return this.label(pdf ? 'toolbar.exportPdfFailed' : 'toolbar.exportMarkdownFailed');
    }
    return this.label(pdf ? 'toolbar.exportingPdf' : 'toolbar.exportingMarkdown');
  });

  /** @internal */
  protected readonly classes: Signal<string> = computed(() =>
    ['docx-export-dialog', this.pending() ? 'docx-export-dialog--pending' : '', this.className()]
      .filter(Boolean)
      .join(' ')
  );
}
