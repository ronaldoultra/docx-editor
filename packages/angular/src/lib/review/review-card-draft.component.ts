import {
  ChangeDetectionStrategy,
  Component,
  ViewEncapsulation,
  input,
  output,
} from '@angular/core';
import { injectTranslation } from '../i18n';
import { DocxReviewComposerComponent } from './review-composer.component';

/**
 * The card of a new comment while the user writes it. The pane places it at the selection.
 *
 * @internal
 */
@Component({
  selector: 'docx-review-card-draft',
  imports: [DocxReviewComposerComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  encapsulation: ViewEncapsulation.None,
  template: `
    <article
      class="docx-review__card"
      data-kind="comment"
      data-draft=""
      data-active=""
      data-testid="review-draft"
    >
      <docx-review-composer
        [label]="translation.t()('formattingBar.addComment')"
        [placeholder]="translation.t()('comments.addComment')"
        [submitLabel]="translation.t()('common.comment')"
        [refusal]="refusal()"
        (submitted)="saved.emit($event)"
        (cancelled)="cancelled.emit()"
      />
    </article>
  `,
})
export class DocxReviewCardDraftComponent {
  /** @internal */
  protected readonly translation = injectTranslation();

  /** The localized reason of the last refused save, or `null`. */
  readonly refusal = input<string | null>(null);
  /** Emits the comment text when the user saves it. */
  readonly saved = output<string>();
  /** Emits when the user cancels the draft. */
  readonly cancelled = output<void>();
}
