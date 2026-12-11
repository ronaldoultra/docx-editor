import {
  ChangeDetectionStrategy,
  Component,
  ViewEncapsulation,
  computed,
  input,
  signal,
  untracked,
  type Signal,
} from '@angular/core';
import type {
  ReviewCommentPlacement,
  ReviewCustomPlacement,
  ReviewRevisionPlacement,
} from '@docx-editor.dev/core/contracts/editor';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import type { TFunction, TranslationKey } from '@docx-editor.dev/core/i18n';
import { injectDocxEditor } from '../context';
import { injectEditorState } from '../editor-state';
import { injectTranslation } from '../i18n';
import { replyToComment, type CommentCardWrite } from './review-comment-actions';
import { DocxReviewCardHeadComponent } from './review-card-head.component';
import { DocxReviewComposerComponent } from './review-composer.component';
import { decideRevision } from './review-revision-actions';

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
 * the replies to it, and the actions Accept, Reject, and Reply. A custom review item uses the
 * same card without a kind label and without actions.
 *
 * Accept and reject are each one engine write, and so one undo step. A change that the engine
 * cannot resolve (`readOnly`) offers Reply only. In viewing mode the card has no actions. A
 * refused write shows the localized reason, and the reply composer keeps the user's text.
 *
 * The text comes from the file, so the template binds it through interpolation only, never
 * as markup.
 *
 * @internal
 */
@Component({
  selector: 'docx-review-card-revision',
  imports: [DocxReviewCardHeadComponent, DocxReviewComposerComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  encapsulation: ViewEncapsulation.None,
  template: `
    @let change = placement();
    @let t = translation.t();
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
          <span class="docx-review__label">{{ t('review.replacedWith') }}</span>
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
      @if (actionable()) {
        @if (replying()) {
          <docx-review-composer
            [label]="t('review.reply')"
            [placeholder]="t('comments.replyPlaceholder')"
            [submitLabel]="t('review.reply')"
            [refusal]="refusal()"
            (submitted)="sendReply($event)"
            (cancelled)="close()"
          />
        } @else {
          <div
            class="docx-review__card-actions"
            role="group"
            [attr.aria-label]="t('review.ariaLabel')"
            (click)="$event.stopPropagation()"
          >
            @if (!change.readOnly) {
              <button
                type="button"
                class="docx-review__text-button"
                data-testid="review-accept"
                (click)="decide('accept')"
              >
                {{ t('review.accept') }}
              </button>
              <button
                type="button"
                class="docx-review__text-button"
                data-testid="review-reject"
                (click)="decide('reject')"
              >
                {{ t('review.reject') }}
              </button>
            }
            <button
              type="button"
              class="docx-review__text-button"
              data-testid="review-reply"
              (click)="openReply()"
            >
              {{ t('review.reply') }}
            </button>
          </div>
          @if (refusal(); as reason) {
            <p class="docx-review__refused" role="alert" data-testid="review-card-refusal">
              {{ reason }}
            </p>
          }
        }
      }
    </article>
  `,
})
export class DocxReviewCardRevisionComponent {
  /** @internal */
  protected readonly translation = injectTranslation();
  private readonly editor = injectDocxEditor();
  private readonly viewing: Signal<boolean> = injectEditorState(
    (snapshot) => snapshot.editingMode === 'viewing'
  );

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

  /** Whether the reply composer is open. @internal */
  protected readonly replying = signal(false);
  /** The localized reason of the last refused write, or `null`. @internal */
  protected readonly refusal = signal<string | null>(null);

  /** Whether the card offers its actions. A custom item has none. @internal */
  protected readonly actionable: Signal<boolean> = computed(
    () => this.kind() !== null && !this.viewing() && this.editor() !== null
  );

  /** @internal */
  protected authorColor(author: string): string | null {
    return this.authorColors().get(author) ?? null;
  }

  /** @internal */
  protected openReply(): void {
    this.refusal.set(null);
    this.replying.set(true);
  }

  /** @internal */
  protected close(): void {
    this.refusal.set(null);
    this.replying.set(false);
  }

  /** @internal */
  protected decide(action: 'accept' | 'reject'): void {
    this.write((editor, key, t) => decideRevision(editor, key, action, t));
  }

  /** @internal */
  protected sendReply(text: string): void {
    this.write((editor, key, t) => replyToComment(editor, key, text, t));
  }

  /** Run one write. A refusal keeps the composer and its text, with the reason. */
  private write(
    run: (editor: DocxEditorInstance, key: string, t: TFunction) => CommentCardWrite
  ): void {
    const editor = untracked(this.editor);
    if (!editor) return;
    const refused = run(editor, untracked(this.placement).key, untracked(this.translation.t));
    if (refused === null) this.close();
    else this.refusal.set(refused);
  }
}
