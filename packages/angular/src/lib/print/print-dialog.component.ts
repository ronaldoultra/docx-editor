import {
  ChangeDetectionStrategy,
  Component,
  ElementRef,
  Injector,
  afterNextRender,
  booleanAttribute,
  computed,
  effect,
  inject,
  input,
  output,
  untracked,
  viewChild,
  type Signal,
} from '@angular/core';
import {
  CHROME_PRINT_DISPLAY_MODES,
  isChromePrintShortcut,
  type ChromePrintSettings,
  type ResolvedChromePrintSettings,
} from '@docx-editor.dev/core/editor';
import { DocxNativeDialogComponent } from '../dialog/native-dialog.component';
import { DocxEditorDialogBase } from '../dialog/packaged-dialog';

let nextId = 0;

/**
 * The dialog of File > Print. With the print settings step on, it first asks which markup
 * prints and whether comments print. It then shows progress while the PDF handler converts the
 * document, and the failure when printing fails. The editor closes it before the browser print
 * dialog opens.
 *
 * Give your own component as the `print` popup entry to replace it. The editor sets the inputs
 * `open`, `pending`, `error`, `url`, `closeHandler`, `choosing`, `settings`,
 * `settingsChangeHandler`, and `printHandler` on that component. Your component can render
 * this dialog with `[preset]="false"` and its own content, and keep the modal and focus
 * behavior.
 *
 * The dialog claims the print shortcut, so the browser does not print the editor page while the
 * PDF is prepared. On the settings step, the shortcut starts printing.
 *
 * @example
 * ```html
 * <docx-editor-print-dialog
 *   [pending]="pending"
 *   [error]="error"
 *   [url]="url"
 *   [closeHandler]="closeHandler"
 * />
 * ```
 *
 * @public
 */
@Component({
  selector: 'docx-editor-print-dialog',
  imports: [DocxNativeDialogComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  host: { style: 'display: contents' },
  template: `
    @if (open()) {
      <docx-native-dialog
        kind="print"
        [role]="error() ? 'alertdialog' : 'dialog'"
        [label]="title()"
        [dismissOutside]="false"
        [className]="classes()"
        [styles]="styles()"
        (dismiss)="close()"
        (dialogKeydown)="onKeydown($event)"
      >
        @if (preset()) {
          @if (form(); as settings) {
            <header class="docx-dialog__header" data-docx-part="print-settings">
              <h2 class="docx-dialog__title">{{ title() }}</h2>
            </header>
            <div class="docx-dialog__body">
              <fieldset class="docx-dialog__fieldset">
                <legend class="docx-dialog__section-label">
                  {{ label('toolbar.printMarkup') }}
                </legend>
                @for (choice of modes; track choice.mode) {
                  <label
                    data-docx-part="field"
                    class="docx-dialog__checkbox-row"
                    [attr.data-docx-field]="choice.mode"
                  >
                    <input
                      type="radio"
                      [name]="id + '-mode'"
                      [checked]="settings.displayMode === choice.mode"
                      (change)="change({ displayMode: choice.mode })"
                    />
                    {{ label(choice.labelKey) }}
                  </label>
                }
              </fieldset>
              <label
                data-docx-part="field"
                data-docx-field="comments"
                class="docx-dialog__checkbox-row"
              >
                <input
                  type="checkbox"
                  [checked]="settings.comments"
                  [attr.aria-describedby]="commentsInPane() ? null : id + '-comments-note'"
                  (change)="onComments($event)"
                />
                {{ label('toolbar.printComments') }}
              </label>
              @if (!commentsInPane()) {
                <p class="docx-dialog__note" [id]="id + '-comments-note'">
                  {{ label('toolbar.printCommentsNote', { mode: label('review.allMarkup') }) }}
                </p>
              }
            </div>
            <footer class="docx-dialog__footer">
              <button type="button" class="docx-dialog__button" (click)="close()">
                {{ label('common.cancel') }}
              </button>
              <button
                type="button"
                class="docx-dialog__button docx-dialog__button--primary"
                (click)="print()"
              >
                {{ label('toolbar.print') }}
              </button>
            </footer>
          } @else {
            <header class="docx-dialog__header">
              @if (pending()) {
                <div class="docx-export-dialog__progress" aria-hidden="true">
                  <span class="docx-export-dialog__spinner"></span>
                </div>
              }
              <h2 class="docx-dialog__title">{{ title() }}</h2>
            </header>
            @if (error()) {
              <div class="docx-dialog__body">
                <p class="docx-export-dialog__message" role="alert">{{ error() }}</p>
              </div>
            }
            <footer class="docx-dialog__footer">
              @if (error() && openUrl()) {
                <a
                  class="docx-dialog__link-button docx-print-dialog__open"
                  target="_blank"
                  rel="noopener noreferrer"
                  [attr.href]="openUrl()"
                >
                  {{ label('toolbar.printOpenPdf') }}
                </a>
              }
              <button type="button" class="docx-dialog__button" #progress (click)="close()">
                {{ label(error() ? 'common.close' : 'common.cancel') }}
              </button>
            </footer>
          }
        }
        <ng-content />
      </docx-native-dialog>
    }
  `,
})
export class DocxEditorPrintDialogComponent extends DocxEditorDialogBase {
  /** True while the PDF handler converts the document. */
  readonly pending = input(false);
  /** The translated failure text, or an empty string. */
  readonly error = input('');
  /**
   * An object URL for the converted PDF when printing failed after the conversion, such as in a
   * browser without a PDF viewer. Otherwise an empty string. The dialog links only to `blob:`
   * URLs.
   */
  readonly url = input('');
  /** True while the dialog shows the print settings, before the conversion starts. */
  readonly choosing = input(false, { transform: booleanAttribute });
  /** The settings that the form shows. */
  readonly settings = input<ResolvedChromePrintSettings | undefined>(undefined);
  /** Called when the user changes a setting, beside the `settingsChange` output. */
  readonly settingsChangeHandler = input<((change: ChromePrintSettings) => void) | undefined>(
    undefined
  );
  /** Called when the user confirms the settings, beside the `printRequest` output. */
  readonly printHandler = input<(() => void) | undefined>(undefined);

  /** Emits the setting that the user changes. */
  readonly settingsChange = output<ChromePrintSettings>();
  /** Emits when the user confirms the settings. */
  readonly printRequest = output<void>();

  /** @internal */
  protected readonly id = `docx-print-${++nextId}`;
  /** @internal */
  protected readonly modes = CHROME_PRINT_DISPLAY_MODES;
  /** The settings while the form shows, or `null`. @internal */
  protected readonly form: Signal<ResolvedChromePrintSettings | null> = computed(() =>
    this.choosing() ? (this.settings() ?? null) : null
  );
  /** @internal */
  protected readonly commentsInPane: Signal<boolean> = computed(
    () => this.form()?.displayMode === 'all-markup'
  );
  /** Only the editor's own object URL becomes a link. @internal */
  protected readonly openUrl: Signal<string | null> = computed(() =>
    this.url().startsWith('blob:') ? this.url() : null
  );
  /** @internal */
  protected readonly title: Signal<string> = computed(() =>
    this.label(
      this.error()
        ? 'toolbar.printFailed'
        : this.form()
          ? 'toolbar.print'
          : 'toolbar.printPreparing'
    )
  );
  /** @internal */
  protected readonly classes: Signal<string> = computed(() =>
    [
      'docx-export-dialog',
      'docx-print-dialog',
      this.pending() ? 'docx-export-dialog--pending' : '',
      this.className(),
    ]
      .filter(Boolean)
      .join(' ')
  );

  private readonly progress = viewChild<ElementRef<HTMLButtonElement>>('progress');

  constructor() {
    super();
    // Confirming the form removes its focused Print button, which leaves the focus on the page
    // behind the modal. The progress view's button takes it, so Escape and Enter still reach
    // the dialog.
    const injector = inject(Injector);
    let before = false;
    effect(() => {
      const now = this.form() !== null;
      const ended = before && !now;
      before = now;
      if (!ended) return;
      afterNextRender(
        () => {
          const button = untracked(this.progress)?.nativeElement;
          const active = button?.ownerDocument.activeElement;
          if (button && (!active || !button.closest('dialog')?.contains(active))) {
            button.focus({ preventScroll: true });
          }
        },
        { injector }
      );
    });
  }

  /** @internal */
  protected change(change: ChromePrintSettings): void {
    this.settingsChange.emit(change);
    untracked(this.settingsChangeHandler)?.(change);
  }

  /** @internal */
  protected onComments(event: Event): void {
    this.change({ comments: (event.target as HTMLInputElement).checked });
  }

  /** @internal */
  protected print(): void {
    this.printRequest.emit();
    untracked(this.printHandler)?.();
  }

  /** @internal */
  protected onKeydown(event: KeyboardEvent): void {
    if (!isChromePrintShortcut(event)) return;
    event.preventDefault();
    // On the settings step a second press confirms. A held key's auto-repeat does not, or the
    // press that opened the dialog would print before the user sees the settings.
    if (untracked(this.form) && !event.repeat) this.print();
  }
}
