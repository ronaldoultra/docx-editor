import { ChangeDetectionStrategy, Component, ViewEncapsulation, input } from '@angular/core';
import type { ReviewCommentPlacement } from '@docx-editor.dev/core/contracts/editor';
import { injectTranslation } from '../i18n';
import { DocxReviewCardHeadComponent } from './review-card-head.component';

/**
 * The card of a comment thread in the review pane: the comment and its replies.
 *
 * Read only for now. The text comes from the file, so the template binds it through
 * interpolation only, never as markup.
 *
 * @internal
 */
@Component({
  selector: 'docx-review-card-comment',
  imports: [DocxReviewCardHeadComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  encapsulation: ViewEncapsulation.None,
  template: `
    @let comment = placement();
    <article
      class="docx-review__card"
      data-kind="comment"
      data-testid="review-card"
      [attr.data-review-key]="comment.key"
      [attr.data-active]="comment.isActive ? '' : null"
      [attr.data-resolved]="comment.resolved ? '' : null"
      [style.--doc-review-author-current]="authorColor(comment.author)"
    >
      <docx-review-card-head
        [author]="comment.author"
        [initials]="comment.initials"
        [date]="comment.date"
      >
        @if (comment.resolved) {
          <span class="docx-review__resolved-status">{{ translation.t()('review.resolved') }}</span>
        }
      </docx-review-card-head>
      <p class="docx-review__text">{{ comment.text }}</p>
      @if (replies().length > 0) {
        <ul class="docx-review__replies">
          @for (reply of replies(); track reply.key) {
            <li
              class="docx-review__reply"
              [attr.data-review-key]="reply.key"
              [style.--doc-review-author-current]="authorColor(reply.author)"
            >
              <docx-review-card-head
                [author]="reply.author"
                [initials]="reply.initials"
                [date]="reply.date"
              />
              <p class="docx-review__text">{{ reply.text }}</p>
            </li>
          }
        </ul>
      }
    </article>
  `,
})
export class DocxReviewCardCommentComponent {
  /** @internal */
  protected readonly translation = injectTranslation();

  /** The top comment of the thread. */
  readonly placement = input.required<ReviewCommentPlacement>();
  /** The replies, in document order. */
  readonly replies = input<readonly ReviewCommentPlacement[]>([]);
  /** The color of each author, as the review chrome draws it. */
  readonly authorColors = input<ReadonlyMap<string, string>>(new Map());

  /** @internal */
  protected authorColor(author: string): string | null {
    return this.authorColors().get(author) ?? null;
  }
}
