import {
  ChangeDetectionStrategy,
  Component,
  ElementRef,
  ViewEncapsulation,
  afterNextRender,
  computed,
  input,
  linkedSignal,
  output,
  viewChild,
  type Signal,
} from '@angular/core';
import { injectTranslation } from '../i18n';

/**
 * The text area of a review card, with a submit and a Cancel button. Comment drafts, edits,
 * and replies use it.
 *
 * Escape cancels. Ctrl+Enter or Cmd+Enter submits. The text stays in the composer until the
 * card closes it, so a refused write keeps what the user typed.
 *
 * @internal
 */
@Component({
  selector: 'docx-review-composer',
  changeDetection: ChangeDetectionStrategy.OnPush,
  encapsulation: ViewEncapsulation.None,
  host: {
    class: 'docx-review__composer',
    '(keydown)': 'onKeyDown($event)',
    '(mousedown)': '$event.stopPropagation()',
    '(click)': '$event.stopPropagation()',
  },
  template: `
    <textarea
      #field
      class="docx-review__composer-input"
      data-testid="review-composer-input"
      [attr.aria-label]="label()"
      [attr.placeholder]="placeholder()"
      [attr.aria-invalid]="refusal() ? 'true' : null"
      [value]="text()"
      (input)="text.set(field.value)"
    ></textarea>
    @if (refusal(); as reason) {
      <p class="docx-review__refused" role="alert" data-testid="review-composer-refusal">
        {{ reason }}
      </p>
    }
    <div class="docx-review__reply-actions">
      <button
        type="button"
        class="docx-review__text-button"
        data-testid="review-composer-cancel"
        (click)="cancelled.emit()"
      >
        {{ translation.t()('common.cancel') }}
      </button>
      <button
        type="button"
        class="docx-review__submit"
        data-testid="review-composer-submit"
        [disabled]="empty()"
        (click)="submit()"
      >
        {{ submitLabel() }}
      </button>
    </div>
  `,
})
export class DocxReviewComposerComponent {
  /** @internal */
  protected readonly translation = injectTranslation();
  private readonly field = viewChild.required<ElementRef<HTMLTextAreaElement>>('field');

  /** The accessible name of the text area. */
  readonly label = input.required<string>();
  /** The placeholder of the text area. */
  readonly placeholder = input<string | null>(null);
  /** The text of the submit button. */
  readonly submitLabel = input.required<string>();
  /** The first text, for an edit. */
  readonly initialText = input<string>('');
  /** The localized reason of the last refused write, or `null`. */
  readonly refusal = input<string | null>(null);

  /** Emits the trimmed text when the user submits it. */
  readonly submitted = output<string>();
  /** Emits when the user cancels, with the Cancel button or Escape. */
  readonly cancelled = output<void>();

  /** The current text. @internal */
  protected readonly text = linkedSignal(() => this.initialText());
  /** @internal */
  protected readonly empty: Signal<boolean> = computed(() => this.text().trim() === '');

  constructor() {
    // The draft opens with the focus in its text area.
    afterNextRender(() => this.field().nativeElement.focus());
  }

  /** Put the focus in the text area. */
  focus(): void {
    this.field().nativeElement.focus();
  }

  /** @internal */
  protected submit(): void {
    const text = this.text().trim();
    if (text !== '') this.submitted.emit(text);
  }

  /** @internal */
  protected onKeyDown(event: KeyboardEvent): void {
    // The keys of the composer must not reach the pages or a menu shortcut.
    event.stopPropagation();
    if (event.key === 'Escape') {
      event.preventDefault();
      this.cancelled.emit();
    } else if (event.key === 'Enter' && (event.ctrlKey || event.metaKey)) {
      event.preventDefault();
      this.submit();
    }
  }
}
