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
import type { ReviewCommentPlacement } from '@docx-editor.dev/core/contracts/editor';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import type { TFunction } from '@docx-editor.dev/core/i18n';
import { injectDocxEditor } from '../context';
import { injectEditorState } from '../editor-state';
import { injectTranslation } from '../i18n';
import {
  deleteComment,
  editComment,
  replyToComment,
  setCommentResolved,
  type CommentCardMode,
  type CommentCardWrite,
} from './review-comment-actions';
import { DocxReviewCardHeadComponent } from './review-card-head.component';
import { DocxReviewComposerComponent } from './review-composer.component';

/**
 * The card of a comment thread in the review pane: the comment, its replies, and the actions
 * Reply, Edit, Resolve or Reopen, and Delete.
 *
 * Each action is one engine write, and so one undo step. Delete asks for a confirmation
 * first. A refused write shows the localized reason, and the composer keeps the user's text.
 * In viewing mode the card has no actions.
 *
 * The text comes from the file, so the template binds it through interpolation only, never
 * as markup.
 *
 * @internal
 */
@Component({
  selector: 'docx-review-card-comment',
  imports: [DocxReviewCardHeadComponent, DocxReviewComposerComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  encapsulation: ViewEncapsulation.None,
  template: `
    @let comment = placement();
    @let t = translation.t();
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
          <span class="docx-review__resolved-status">{{ t('review.resolved') }}</span>
        }
      </docx-review-card-head>
      @if (mode() === 'edit') {
        <docx-review-composer
          [label]="t('comments.editText')"
          [submitLabel]="t('comments.saveEdit')"
          [initialText]="editBase()"
          [refusal]="refusal()"
          (submitted)="saveEdit($event)"
          (cancelled)="close()"
        />
      } @else {
        <p class="docx-review__text">{{ comment.text }}</p>
      }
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
        @switch (mode()) {
          @case ('reply') {
            <docx-review-composer
              [label]="t('review.reply')"
              [placeholder]="t('comments.replyPlaceholder')"
              [submitLabel]="t('review.reply')"
              [refusal]="refusal()"
              (submitted)="sendReply($event)"
              (cancelled)="close()"
            />
          }
          @case ('delete') {
            <div
              class="docx-review__confirm"
              role="group"
              data-testid="review-delete-confirm"
              [attr.aria-label]="t('review.deleteComment')"
              (click)="$event.stopPropagation()"
            >
              <p class="docx-review__confirm-text">{{ t('comments.deleteConfirm') }}</p>
              <div class="docx-review__reply-actions">
                <button
                  type="button"
                  class="docx-review__text-button"
                  data-testid="review-delete-cancel"
                  (click)="close()"
                >
                  {{ t('common.cancel') }}
                </button>
                <button
                  type="button"
                  class="docx-review__submit"
                  data-destructive=""
                  data-testid="review-delete-confirm-button"
                  (click)="confirmDelete()"
                >
                  {{ t('comments.delete') }}
                </button>
              </div>
            </div>
          }
          @case ('idle') {
            <div
              class="docx-review__card-actions"
              role="group"
              [attr.aria-label]="t('comments.actions')"
              (click)="$event.stopPropagation()"
            >
              <button
                type="button"
                class="docx-review__text-button"
                data-testid="review-reply"
                (click)="openMode('reply')"
              >
                {{ t('review.reply') }}
              </button>
              <button
                type="button"
                class="docx-review__text-button"
                data-testid="review-edit"
                (click)="openMode('edit')"
              >
                {{ t('comments.edit') }}
              </button>
              <button
                type="button"
                class="docx-review__text-button"
                data-testid="review-resolve"
                [attr.aria-pressed]="comment.resolved"
                (click)="toggleResolved()"
              >
                {{ comment.resolved ? t('comments.reopen') : t('comments.resolve') }}
              </button>
              <button
                type="button"
                class="docx-review__text-button"
                data-destructive=""
                data-testid="review-delete-comment"
                (click)="openMode('delete')"
              >
                {{ t('comments.delete') }}
              </button>
            </div>
          }
        }
        @if (mode() !== 'reply' && mode() !== 'edit' && refusal(); as reason) {
          <p class="docx-review__refused" role="alert" data-testid="review-card-refusal">
            {{ reason }}
          </p>
        }
      }
    </article>
  `,
})
export class DocxReviewCardCommentComponent {
  /** @internal */
  protected readonly translation = injectTranslation();
  private readonly editor = injectDocxEditor();
  private readonly viewing: Signal<boolean> = injectEditorState(
    (snapshot) => snapshot.editingMode === 'viewing'
  );

  /** The top comment of the thread. */
  readonly placement = input.required<ReviewCommentPlacement>();
  /** The replies, in document order. */
  readonly replies = input<readonly ReviewCommentPlacement[]>([]);
  /** The color of each author, as the review chrome draws it. */
  readonly authorColors = input<ReadonlyMap<string, string>>(new Map());

  /** What the card shows below its text. @internal */
  protected readonly mode = signal<CommentCardMode>('idle');
  /** The localized reason of the last refused write, or `null`. @internal */
  protected readonly refusal = signal<string | null>(null);
  /** The comment text when the edit started. @internal */
  protected readonly editBase = signal('');

  /** Whether the card offers its actions. @internal */
  protected readonly actionable: Signal<boolean> = computed(
    () => !this.viewing() && !this.placement().readOnly && this.editor() !== null
  );

  /** @internal */
  protected authorColor(author: string): string | null {
    return this.authorColors().get(author) ?? null;
  }

  /** @internal */
  protected openMode(mode: Exclude<CommentCardMode, 'idle'>): void {
    if (mode === 'edit') this.editBase.set(untracked(this.placement).text);
    this.refusal.set(null);
    this.mode.set(mode);
  }

  /** @internal */
  protected close(): void {
    this.refusal.set(null);
    this.mode.set('idle');
  }

  /** @internal */
  protected sendReply(text: string): void {
    this.write((editor, key, t) => replyToComment(editor, key, text, t));
  }

  /** @internal */
  protected saveEdit(text: string): void {
    const base = untracked(this.editBase);
    this.write((editor, key, t) => editComment(editor, key, text, base, t));
  }

  /** @internal */
  protected toggleResolved(): void {
    const resolved = !untracked(this.placement).resolved;
    this.write((editor, key, t) => setCommentResolved(editor, key, resolved, t));
  }

  /** @internal */
  protected confirmDelete(): void {
    this.write((editor, key, t) => deleteComment(editor, key, t));
  }

  /**
   * Run one write. It closes the open composer when it lands, and keeps the composer and its
   * text with the reason when the engine refuses it.
   */
  private write(
    run: (editor: DocxEditorInstance, key: string, t: TFunction) => CommentCardWrite
  ): void {
    const editor = untracked(this.editor);
    if (!editor) return;
    const refused = run(editor, untracked(this.placement).key, untracked(this.translation.t));
    if (refused === null) {
      this.close();
      return;
    }
    this.refusal.set(refused);
    // A refused delete goes back to the actions, with the reason below them.
    if (untracked(this.mode) === 'delete') this.mode.set('idle');
  }
}
