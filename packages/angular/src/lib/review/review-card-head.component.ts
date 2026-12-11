import {
  ChangeDetectionStrategy,
  Component,
  ViewEncapsulation,
  computed,
  input,
  type Signal,
} from '@angular/core';
import { injectTranslation } from '../i18n';

/**
 * The head of a review card or a reply: the author's initials, the name, and the date.
 *
 * Every value comes from the file, so the template binds it through interpolation only.
 *
 * @internal
 */
@Component({
  selector: 'docx-review-card-head',
  changeDetection: ChangeDetectionStrategy.OnPush,
  encapsulation: ViewEncapsulation.None,
  host: { class: 'docx-review__head' },
  template: `
    <span class="docx-review__avatar" aria-hidden="true">{{ initials() }}</span>
    <span class="docx-review__meta">
      <span class="docx-review__author">{{ authorName() }}</span>
      @if (date(); as stamp) {
        <time class="docx-review__time" [attr.datetime]="stamp">{{ dateText() }}</time>
      }
    </span>
    <ng-content />
  `,
})
export class DocxReviewCardHeadComponent {
  private readonly translation = injectTranslation();

  /** The `w:author` value. */
  readonly author = input.required<string>();
  /** The initials that the engine derived. */
  readonly initials = input.required<string>();
  /** The `w:date` value, absent when the file has none. */
  readonly date = input<string | undefined>(undefined);

  /** The name, or the localized unknown author. @internal */
  protected readonly authorName: Signal<string> = computed(
    () => this.author().trim() || this.translation.t()('comments.unknown')
  );

  /** The date in the chrome language, or the file value when it is not a date. @internal */
  protected readonly dateText: Signal<string> = computed(() =>
    formatReviewDate(this.date() ?? '', this.translation.lang())
  );
}

/**
 * Format a `w:date` value for a card. A value that is not a date shows as the file wrote it.
 *
 * @internal
 */
export function formatReviewDate(value: string, lang: string): string {
  const time = Date.parse(value);
  if (!Number.isFinite(time)) return value;
  try {
    return new Intl.DateTimeFormat(lang, { dateStyle: 'medium', timeStyle: 'short' }).format(time);
  } catch {
    return new Date(time).toISOString();
  }
}
