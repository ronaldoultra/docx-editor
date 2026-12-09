import {
  ChangeDetectionStrategy,
  Component,
  DestroyRef,
  Directive,
  ElementRef,
  Injectable,
  NgZone,
  ViewEncapsulation,
  afterRenderEffect,
  computed,
  effect,
  inject,
  input,
  signal,
  untracked,
  type Signal,
} from '@angular/core';
import type {
  ReviewCommentPlacement,
  ReviewCustomPlacement,
  ReviewItemPlacement,
  ReviewRevisionPlacement,
} from '@docx-editor.dev/core/contracts/editor';
import { hostWindowOf } from '@docx-editor.dev/core/editor';
import { injectDocxEditorContext } from '../context';
import { injectEditorState } from '../editor-state';
import { injectTranslation } from '../i18n';
import { injectReviewAuthors } from './review-authors';
import { DocxReviewCardCommentComponent } from './review-card-comment.component';
import { DocxReviewCardDraftComponent } from './review-card-draft.component';
import { layoutReviewCards, type ReviewCardPosition } from './review-card-layout';
import { DocxReviewCardRevisionComponent } from './review-card-revision.component';
import { injectReviewPaneDraft, type ReviewPaneDraftState } from './review-pane-draft';
import { injectReviewRailRegistry } from './review-rail';

/** The space between two cards, in pixels. */
const CARD_GAP = 8;

const NO_PLACEMENTS: readonly ReviewItemPlacement[] = [];
const NO_REPLIES: readonly ReviewCommentPlacement[] = [];

/** The key of the comment draft card. No engine key has this form. */
const DRAFT_KEY = 'docx-review-pane:draft';

/** A top-level review item: a comment thread, a tracked change, or a custom item. @internal */
export type ReviewPaneItem =
  ReviewCommentPlacement | ReviewRevisionPlacement | ReviewCustomPlacement;

/**
 * One card of the pane: a top-level item, its replies, and where it sits. The comment draft
 * has a `null` placement.
 *
 * @internal
 */
export interface ReviewPaneCard {
  readonly key: string;
  readonly top: number;
  readonly placement: ReviewPaneItem | null;
  readonly replies: readonly ReviewCommentPlacement[];
}

/** What the pane stacks: the items, and the draft in its document place. */
interface ReviewPaneEntry {
  readonly key: string;
  readonly anchorY: number | null;
  readonly isActive: boolean;
  readonly placement: ReviewPaneItem | null;
}

/**
 * Put the draft among the items: before the first item whose anchor is below the draft's,
 * or last when the draft has no anchor.
 *
 * @internal
 */
export function withReviewDraft(
  items: readonly ReviewPaneItem[],
  draft: ReviewPaneDraftState | null
): readonly ReviewPaneEntry[] {
  const entries: ReviewPaneEntry[] = items.map((item) => ({
    key: item.key,
    anchorY: item.anchorY,
    isActive: item.isActive,
    placement: item,
  }));
  if (!draft) return entries;
  const anchor = draft.anchorY;
  const index =
    anchor === null
      ? -1
      : entries.findIndex((entry) => entry.anchorY !== null && entry.anchorY > anchor);
  const card = { key: DRAFT_KEY, anchorY: anchor, isActive: true, placement: null };
  entries.splice(index === -1 ? entries.length : index, 0, card);
  return entries;
}

/** The top-level items and the replies of each one, by key. */
interface ReviewPaneThreads {
  readonly items: readonly ReviewPaneItem[];
  readonly replies: ReadonlyMap<string, readonly ReviewCommentPlacement[]>;
}

/**
 * Split the queue into cards and replies. A comment that answers another comment or a tracked
 * change shows inside the card of its parent, so it gets no card of its own.
 *
 * @internal
 */
export function reviewPaneThreads(placements: readonly ReviewItemPlacement[]): ReviewPaneThreads {
  const comments = new Map<string, ReviewCommentPlacement>();
  for (const placement of placements) {
    if (placement.kind === 'comment') comments.set(placement.id, placement);
  }
  const items: ReviewPaneItem[] = [];
  const replies = new Map<string, readonly ReviewCommentPlacement[]>();
  for (const placement of placements) {
    if (
      placement.kind === 'comment' &&
      (placement.parentId !== undefined || placement.parentRevisionId !== undefined)
    ) {
      continue;
    }
    items.push(placement);
    const found: ReviewCommentPlacement[] = [];
    for (const id of placement.replyIds) {
      const reply = comments.get(id);
      if (reply) found.push(reply);
    }
    if (found.length > 0) replies.set(placement.key, found);
  }
  return { items, replies };
}

/**
 * The card heights that the pane measured, by key. A height stays after its card leaves the
 * DOM, so a card outside the viewport keeps its place in the stack.
 *
 * @internal
 */
@Injectable()
export class DocxReviewCardHeights {
  private readonly heights = new Map<string, number>();
  private readonly version = signal(0);

  /** The heights. Read it in a reactive context to follow each change. */
  read(): ReadonlyMap<string, number> {
    this.version();
    return this.heights;
  }

  /** Record a measured height. A zero height is a card that is not laid out yet. */
  report(key: string, height: number): void {
    if (!(height > 0) || this.heights.get(key) === height) return;
    this.heights.set(key, height);
    this.version.update((value) => value + 1);
  }
}

/**
 * Measure the height of one card slot and report it to the pane.
 *
 * @internal
 */
@Directive({ selector: '[docxReviewCardMeasure]' })
export class DocxReviewCardMeasureDirective {
  /** The key of the card. */
  readonly docxReviewCardMeasure = input.required<string>();

  constructor() {
    const element: HTMLElement = inject(ElementRef).nativeElement;
    const heights = inject(DocxReviewCardHeights);
    const report = () =>
      heights.report(untracked(this.docxReviewCardMeasure), element.offsetHeight);
    afterRenderEffect(() => {
      this.docxReviewCardMeasure();
      report();
    });
    const Observer = hostWindowOf(element).ResizeObserver;
    if (typeof Observer !== 'function') return;
    const zone = inject(NgZone);
    const observer = zone.runOutsideAngular(() => new Observer(() => report()));
    observer.observe(element);
    inject(DestroyRef).onDestroy(() => observer.disconnect());
  }
}

/**
 * The review pane: one card for each comment thread and each tracked change of the open
 * document, beside the text that the card is about.
 *
 * Put it inside `<docx-editor-viewport>`, after `<docx-editor-content>`, so the cards scroll
 * with the pages. The pane registers a review column with `ReviewRailContext`, so the viewport
 * reserves the review gutter. It shows its cards only while the engine reports the review pane
 * as open. The engine needs a review module, such as `createReviewModule()`.
 *
 * A click on a card makes its item active on the page. The active card follows the engine:
 * when the caret enters a commented or revised range, its card becomes active and the pane
 * scrolls it into view. That scroll moves only the scroll container of the pane.
 *
 * @example
 * ```html
 * <ng-container docxEditorRoot [document]="bytes" [modules]="modules">
 *   <docx-editor-viewport>
 *     <docx-editor-content />
 *     <docx-editor-review-pane />
 *   </docx-editor-viewport>
 * </ng-container>
 * ```
 *
 * @public
 */
@Component({
  selector: 'docx-editor-review-pane',
  imports: [
    DocxReviewCardCommentComponent,
    DocxReviewCardDraftComponent,
    DocxReviewCardRevisionComponent,
    DocxReviewCardMeasureDirective,
  ],
  providers: [DocxReviewCardHeights],
  changeDetection: ChangeDetectionStrategy.OnPush,
  encapsulation: ViewEncapsulation.None,
  host: {
    class: 'docx-review-pane',
    role: 'complementary',
    'data-testid': 'docx-review-pane',
    '[attr.aria-label]': "translation.t()('review.ariaLabel')",
    '[attr.data-open]': "open() ? '' : null",
  },
  template: `
    <div class="docx-review" [attr.data-open]="open() ? '' : null">
      @if (open()) {
        @if (entries().length === 0) {
          <p class="docx-review__empty" data-testid="review-empty">
            {{ translation.t()('review.empty') }}
          </p>
        } @else {
          <div class="docx-review__list">
            @for (card of visibleCards(); track card.key) {
              <div
                class="docx-review__slot"
                [style.top.px]="card.top"
                [attr.data-card-key]="card.key"
                [docxReviewCardMeasure]="card.key"
                (click)="activate(card)"
              >
                @if (card.placement === null) {
                  <docx-review-card-draft
                    [refusal]="draft.state()?.refusal ?? null"
                    (saved)="draft.save($event)"
                    (cancelled)="draft.cancel()"
                  />
                } @else if (card.placement.kind === 'comment') {
                  <docx-review-card-comment
                    [placement]="card.placement"
                    [replies]="card.replies"
                    [authorColors]="authorColors()"
                  />
                } @else {
                  <docx-review-card-revision
                    [placement]="card.placement"
                    [replies]="card.replies"
                    [authorColors]="authorColors()"
                  />
                }
              </div>
            }
          </div>
        }
      }
    </div>
  `,
})
export class DocxEditorReviewPaneComponent {
  /** @internal */
  protected readonly translation = injectTranslation();
  private readonly context = injectDocxEditorContext();
  private readonly element: HTMLElement = inject(ElementRef).nativeElement;
  private readonly heights = inject(DocxReviewCardHeights);
  private readonly authors = injectReviewAuthors();
  /** The comment draft. Registering it serves the Add comment controls. @internal */
  protected readonly draft = injectReviewPaneDraft();

  /** Whether the engine reports the review pane as open. @internal */
  protected readonly open: Signal<boolean> = injectEditorState(
    (snapshot) => snapshot.reviewPaneOpen === true
  );

  /**
   * The queue of the engine. The engine memoizes it per review revision and keeps the array
   * reference while no placement changes, so a root change that moves nothing does not
   * re-render the cards. It is read on each root change, and not only when the review
   * revision moves, because a new layout moves the anchors without a new revision.
   */
  private readonly placements: Signal<readonly ReviewItemPlacement[]> = computed(() => {
    this.context?.revision();
    const editor = this.context?.editor() ?? null;
    if (!editor) return NO_PLACEMENTS;
    // Without a review module the engine returns an empty queue.
    return untracked(() => editor.getReviewItems());
  });

  /** Layout points to CSS pixels, zoom included. */
  private readonly scale: Signal<number> = computed(() => {
    this.context?.revision();
    const editor = this.context?.editor() ?? null;
    return editor ? untracked(() => editor.getRenderScale()) : 1;
  });

  /** @internal */
  protected readonly threads: Signal<ReviewPaneThreads> = computed(() =>
    reviewPaneThreads(this.placements())
  );

  /** The cards to stack, with the draft in its place. @internal */
  protected readonly entries: Signal<readonly ReviewPaneEntry[]> = computed(() =>
    withReviewDraft(this.threads().items, this.draft.state())
  );

  /** @internal */
  protected readonly authorColors: Signal<ReadonlyMap<string, string>> = computed(
    () => new Map(this.authors().map((info) => [info.author, info.color] as const))
  );

  /** The top of the page stack in the pane's own coordinates. */
  private readonly origin = signal(0);
  /** The scroll position and height of the viewport. */
  private readonly view = signal({ top: 0, height: 0 });

  private readonly positions: Signal<readonly ReviewCardPosition[]> = computed(() => {
    const origin = this.origin();
    const scale = this.scale();
    const anchors = this.entries().map((entry) => ({
      key: entry.key,
      anchorY: entry.anchorY === null ? null : origin + entry.anchorY * scale,
    }));
    return layoutReviewCards(anchors, this.heights.read(), CARD_GAP);
  });

  /**
   * The cards to render: the ones inside the viewport plus one screen above and below it, and
   * the active card. Without a measured viewport, every card renders.
   *
   * @internal
   */
  protected readonly visibleCards: Signal<readonly ReviewPaneCard[]> = computed(() => {
    const { replies } = this.threads();
    const entries = this.entries();
    const positions = this.positions();
    const { top, height } = this.view();
    const low = top - height;
    const high = top + 2 * height;
    const cards: ReviewPaneCard[] = [];
    for (let index = 0; index < entries.length; index += 1) {
      const entry = entries[index]!;
      const position = positions[index]!;
      const near =
        height <= 0 ||
        (position.top + position.height >= low && position.top <= high) ||
        entry.isActive;
      if (!near) continue;
      cards.push({
        key: entry.key,
        top: position.top,
        placement: entry.placement,
        replies: replies.get(entry.key) ?? NO_REPLIES,
      });
    }
    return cards;
  });

  /** The key of the active card, or `null`. */
  private readonly activeKey: Signal<string | null> = computed(
    () => this.threads().items.find((item) => item.isActive)?.key ?? null
  );

  /**
   * Make the item of a card active on the page. A card without a range, and the draft, do
   * nothing. The card's buttons and composer stop their clicks, so they never get here.
   *
   * @internal
   */
  protected activate(card: ReviewPaneCard): void {
    const placement = card.placement;
    const editor = this.context ? untracked(this.context.editor) : null;
    if (!editor || placement === null || !placement.activatable || placement.isActive) return;
    editor.setActiveReviewItem(placement.key);
  }

  /** Scroll the slot of `key` into view inside the scroll container, by the minimum. */
  private revealCard(key: string): void {
    const scroller = this.element.closest<HTMLElement>('.docx-editor__scroll-container');
    if (!scroller) return;
    let slot: HTMLElement | null = null;
    for (const candidate of this.element.querySelectorAll<HTMLElement>('[data-card-key]')) {
      if (candidate.dataset['cardKey'] === key) slot = candidate;
    }
    if (!slot) return;
    const view = scroller.getBoundingClientRect();
    const box = slot.getBoundingClientRect();
    // jsdom and a hidden pane lay nothing out.
    if (view.height <= 0 || box.height <= 0) return;
    if (box.top < view.top) scroller.scrollTop -= view.top - box.top;
    else if (box.bottom > view.bottom) {
      scroller.scrollTop += Math.min(box.bottom - view.bottom, box.top - view.top);
    }
  }

  constructor() {
    const rail = injectReviewRailRegistry();
    const release = untracked(rail).register();
    const destroyRef = inject(DestroyRef);
    destroyRef.onDestroy(release);

    // A pane that closes drops its draft, and the draft's pin with it.
    effect(() => {
      if (!this.open() && untracked(this.draft.state) !== null)
        untracked(() => this.draft.cancel());
    });

    // The cards follow the page stack, so the pane measures where the stack starts. Only the
    // origin of the content element is read, never the painted pages.
    afterRenderEffect(() => {
      this.placements();
      this.scale();
      const content = this.context?.contentElement() ?? null;
      if (!content) return;
      const offset = content.getBoundingClientRect().top - this.element.getBoundingClientRect().top;
      if (Number.isFinite(offset) && offset !== untracked(this.origin)) this.origin.set(offset);
    });

    // The active card scrolls into view once each time the active item changes.
    let revealed: string | null = null;
    afterRenderEffect(() => {
      const key = this.activeKey();
      if (key === revealed) return;
      revealed = key;
      if (key !== null) this.revealCard(key);
    });

    const zone = inject(NgZone);
    effect((onCleanup) => {
      const scroller = this.element.closest<HTMLElement>('.docx-editor__scroll-container');
      if (!scroller) return;
      const view = hostWindowOf(scroller);
      let frame = 0;
      const read = () => {
        frame = 0;
        const next = { top: scroller.scrollTop, height: scroller.clientHeight };
        const current = untracked(this.view);
        if (next.top !== current.top || next.height !== current.height) this.view.set(next);
      };
      const schedule = () => {
        if (frame === 0) frame = view.requestAnimationFrame(read);
      };
      read();
      zone.runOutsideAngular(() => {
        scroller.addEventListener('scroll', schedule, { passive: true });
        view.addEventListener('resize', schedule);
      });
      onCleanup(() => {
        scroller.removeEventListener('scroll', schedule);
        view.removeEventListener('resize', schedule);
        if (frame !== 0) view.cancelAnimationFrame(frame);
      });
    });
  }
}
