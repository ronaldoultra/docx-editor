import {
  ChangeDetectionStrategy,
  Component,
  ViewEncapsulation,
  computed,
  input,
  type Signal,
} from '@angular/core';
import type {
  ReviewCommentPlacement,
  ReviewCustomPlacement,
  ReviewRevisionPlacement,
} from '@docx-editor.dev/core/contracts/editor';
import type { TranslationKey } from '@docx-editor.dev/core/i18n';
import { injectTranslation } from '../i18n';
import { DocxReviewCardHeadComponent } from './review-card-head.component';

/** The label key of each revision kind. */
const KIND_LABELS: Readonly<Record<ReviewRevisionPlacement['revisionKind'], TranslationKey>> = {
  insert: 'review.inserted',
  delete: 'review.deleted',
  replace: 'review.replaced',
  moveFrom: 'review.movedFrom',
  moveTo: 'review.movedTo',
  format: 'revisions.runPropertiesChanged',
  paragraphMark: 'review.trackedChange',
  structural: 'review.structural',
};

/**
 * The card of a tracked change in the review pane: the kind of change, the words it covers,
 * and the replies to it. A custom review item uses the same card without a kind label.
 *
 * Read only for now. The text comes from the file, so the template binds it through
 * interpolation only, never as markup.
 *
 * @internal
 */
@Component({
  selector: 'docx-review-card-revision',
  imports: [DocxReviewCardHeadComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  encapsulation: ViewEncapsulation.None,
  template: `
    @let change = placement();
    <article
      class="docx-review__card"
      data-testid="review-card"
      [attr.data-kind]="kind() ?? 'custom'"
      [attr.data-review-key]="change.key"
      [attr.data-active]="change.isActive ? '' : null"
      [style.--doc-review-author-current]="authorColor(change.author)"
    >
      <docx-review-card-head
        [author]="change.author"
        [initials]="change.initials"
        [date]="change.date"
      />
      <div class="docx-review__summary">
        @if (label(); as text) {
          <span class="docx-review__label" [attr.data-kind]="kind()">{{ text }}</span>
        }
        @if (replacedText(); as removed) {
          <span class="docx-review__text docx-review__removed">{{ removed }}</span>
          <span class="docx-review__label">{{ translation.t()('review.replacedWith') }}</span>
        }
        @if (change.text) {
          <span class="docx-review__text">{{ change.text }}</span>
        }
      </div>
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
export class DocxReviewCardRevisionComponent {
  /** @internal */
  protected readonly translation = injectTranslation();

  /** The tracked change, or a custom review item. */
  readonly placement = input.required<ReviewRevisionPlacement | ReviewCustomPlacement>();
  /** The replies, in document order. */
  readonly replies = input<readonly ReviewCommentPlacement[]>([]);
  /** The color of each author, as the review chrome draws it. */
  readonly authorColors = input<ReadonlyMap<string, string>>(new Map());

  /** The revision kind, or `null` for a custom item. @internal */
  protected readonly kind: Signal<ReviewRevisionPlacement['revisionKind'] | null> = computed(() => {
    const change = this.placement();
    return change.kind === 'revision' ? change.revisionKind : null;
  });

  /** The localized kind label, or `null` for a custom item. @internal */
  protected readonly label: Signal<string | null> = computed(() => {
    const kind = this.kind();
    return kind === null ? null : this.translation.t()(KIND_LABELS[kind] ?? 'review.trackedChange');
  });

  /** The words that a replacement removes. @internal */
  protected readonly replacedText: Signal<string | null> = computed(() => {
    const change = this.placement();
    return change.kind === 'revision' && change.revisionKind === 'replace'
      ? (change.replacedText ?? null)
      : null;
  });

  /** @internal */
  protected authorColor(author: string): string | null {
    return this.authorColors().get(author) ?? null;
  }
}
