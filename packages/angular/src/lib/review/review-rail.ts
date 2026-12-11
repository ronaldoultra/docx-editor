import {
  Injectable,
  InjectionToken,
  computed,
  effect,
  inject,
  signal,
  untracked,
  type Signal,
} from '@angular/core';
import { runToolbarCommand } from '@docx-editor.dev/core/editor';
import { DocxEditorContext } from '../context';

/**
 * The review columns of one editor root. A column registers here, so the viewport reserves the
 * review gutter and the Add comment controls reach the column.
 *
 * @public
 */
export interface ReviewRailRegistry {
  /**
   * Review columns registered through `register`: the packaged rail, and any column that
   * serves comment drafts. The Add comment controls in the toolbar and the context menu
   * appear only while this is above zero.
   */
  readonly mounted: number;
  /**
   * Register a review column that serves comment drafts. Also reserves the review gutter.
   * Call it on mount, together with `registerCommentDraft`. Returns the unregister function.
   */
  readonly register: () => () => void;
  /**
   * Claims registered through `reserveGutter`: columns that need the review gutter but
   * serve no comment draft. The viewport reserves the gutter while `mounted + gutters` is
   * above zero.
   */
  readonly gutters?: number;
  /** Reserve the review gutter without showing comment controls. Returns the release. */
  readonly reserveGutter?: () => () => void;
  /**
   * Receive the Add comment requests. The handler takes no arguments: it reads the
   * selection's position with `getSelectionPlacement`, pins the selection with
   * `retainSelection`, and opens the pane. Release the pin with `releaseSelection` when the
   * draft closes or is cancelled. The most recently registered handler receives each request.
   * Do not register while the column cannot open a draft, such as in viewing mode: a request
   * counts as served once a handler runs. While a handler is registered, the
   * `review.addComment` control is enabled. Returns the unregister function.
   */
  readonly registerCommentDraft: (handler: () => void) => () => void;
  /**
   * Send an Add comment request through the `review.addComment` control. The most recent
   * registration receives it. Returns `true` when a handler ran, even if it then opened
   * nothing, and `false` when the control is disabled.
   */
  readonly requestCommentDraft: () => boolean;
}

/** Whether anything under the root claims the review gutter. @internal */
export function claimsReviewGutter(registry: ReviewRailRegistry | null | undefined): boolean {
  return (registry?.mounted ?? 0) + (registry?.gutters ?? 0) > 0;
}

/**
 * The review rail registry of the enclosing editor root. The value is a new object after each
 * change of `mounted` or `gutters`, so a reader of the signal follows the counts.
 *
 * @example
 * ```ts
 * const rail = inject(ReviewRailContext);
 * const release = rail().register();
 * inject(DestroyRef).onDestroy(release);
 * ```
 *
 * @public
 */
export const ReviewRailContext: InjectionToken<Signal<ReviewRailRegistry>> = new InjectionToken<
  Signal<ReviewRailRegistry>
>('ReviewRailContext', {
  // Outside a root, nothing registers and no request is served.
  factory: () => DETACHED_RAIL,
});

const DETACHED_RAIL: Signal<ReviewRailRegistry> = signal<ReviewRailRegistry>({
  mounted: 0,
  register: () => () => {},
  registerCommentDraft: () => () => {},
  requestCommentDraft: () => false,
}).asReadonly();

/**
 * The state behind `ReviewRailContext` for one root. The root provides it.
 *
 * @internal
 */
@Injectable()
export class DocxReviewRail {
  private readonly context = inject(DocxEditorContext);
  private readonly railCount = signal(0);
  private readonly gutterCount = signal(0);
  private readonly draftHandlers: Array<() => void> = [];
  private readonly draftCount = signal(0);

  private readonly reserveGutter = (): (() => void) => {
    this.gutterCount.update((count) => count + 1);
    return once(() => this.gutterCount.update((count) => Math.max(0, count - 1)));
  };

  private readonly register = (): (() => void) => {
    this.railCount.update((count) => count + 1);
    return once(() => this.railCount.update((count) => Math.max(0, count - 1)));
  };

  private readonly registerCommentDraft = (handler: () => void): (() => void) => {
    this.draftHandlers.push(handler);
    this.draftCount.update((count) => count + 1);
    return () => {
      const index = this.draftHandlers.indexOf(handler);
      if (index === -1) return;
      this.draftHandlers.splice(index, 1);
      this.draftCount.update((count) => Math.max(0, count - 1));
    };
  };

  private readonly requestCommentDraft = (): boolean => {
    const editor = untracked(this.context.editor);
    return editor !== null && runToolbarCommand(editor, 'review.addComment').ok;
  };

  /** The registry, with a new value after each change of the counts. */
  readonly registry: Signal<ReviewRailRegistry> = computed(() => ({
    mounted: this.railCount(),
    register: this.register,
    gutters: this.gutterCount(),
    reserveGutter: this.reserveGutter,
    registerCommentDraft: this.registerCommentDraft,
    requestCommentDraft: this.requestCommentDraft,
  }));

  constructor() {
    // The engine decides whether Add comment is enabled, so the handlers registered here
    // reach it as one registration, while any exists. The latest handler receives each request.
    effect((onCleanup) => {
      const editor = this.context.editor();
      if (!editor || this.draftCount() === 0) return;
      const release = editor.setCommentDraftChrome({
        onRequest: () => this.draftHandlers.at(-1)?.(),
      });
      onCleanup(release);
    });
  }
}

/** A release that runs once, so a second call cannot take another column's claim. */
function once(release: () => void): () => void {
  let done = false;
  return () => {
    if (done) return;
    done = true;
    release();
  };
}

/** The review rail registry of the enclosing root, or a detached one outside a root. @internal */
export function injectReviewRailRegistry(): Signal<ReviewRailRegistry> {
  return inject(ReviewRailContext);
}
