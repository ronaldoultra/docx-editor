import {
  ChangeDetectionStrategy,
  Component,
  booleanAttribute,
  computed,
  inject,
  input,
  type Signal,
} from '@angular/core';
import { injectEditorCommand, type EditorCommandState } from '../editor-command';
import { injectEditorState } from '../editor-state';
import { injectReviewRailRegistry } from '../review/review-rail';
import { DocxChromeIconComponent } from './chrome-icon.component';
import { DOCX_TOOLBAR_PLACEMENT, DocxToolbarState, injectToolbarLabel } from './toolbar-context';
import { chromeControlForSlot, guardToolbarMousedown } from './toolbar-registry';

const ADD_COMMENT_CONTROL = chromeControlForSlot('review.addComment');

/**
 * Add comment (`review.addComment`): opens a comment draft on the selection in the composed
 * review rail. It is not part of the default toolbar arrangement; place it in a host toolbar
 * group or a `[preset]="false"` toolbar.
 *
 * Enabled state and the disabled reason come from `toolbarCommandState`, with the viewing-mode
 * hint while the editor is in viewing mode. Without a mounted review rail, the part renders
 * nothing. Content inside the element replaces the default icon in the bar.
 *
 * @example
 * ```html
 * <fieldset docxEditorToolbar>
 *   <ng-template docxToolbarGroup="review">
 *     <docx-toolbar-add-comment />
 *   </ng-template>
 * </fieldset>
 * ```
 *
 * @public
 */
@Component({
  selector: 'docx-toolbar-add-comment',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxChromeIconComponent],
  host: { style: 'display: contents' },
  template: `@if (shown()) {
    <button
      type="button"
      data-slot="review.addComment"
      [class]="buttonClass()"
      [disabled]="!command.isEnabled()"
      [attr.data-disabled]="command.isEnabled() ? null : ''"
      [attr.aria-label]="text()"
      [attr.title]="reason() ?? text()"
      (mousedown)="guard($event)"
      (click)="run()"
    >
      @if (panel) {
        <span class="docx-toolbar__more-command-icon" aria-hidden="true">
          @if (paths; as icon) {
            <svg [docxChromeIcon]="icon"></svg>
          }
        </span>
        <span class="docx-toolbar__more-command-label">{{ text() }}</span>
      } @else {
        <ng-content>
          @if (paths; as icon) {
            <svg [docxChromeIcon]="icon"></svg>
          }
        </ng-content>
      }
    </button>
  }`,
})
export class DocxToolbarAddCommentComponent {
  /** Extra classes for the button. */
  readonly className = input<string | undefined>(undefined);
  /** Render nothing. */
  readonly hidden = input(false, { transform: booleanAttribute });

  private readonly rail = injectReviewRailRegistry();
  private readonly label = injectToolbarLabel();
  private readonly viewing = injectEditorState((snapshot) => snapshot.editingMode === 'viewing');
  private readonly toolbar = inject(DocxToolbarState, { optional: true });

  /** @internal */
  protected readonly panel: boolean = inject(DOCX_TOOLBAR_PLACEMENT) === 'panel';
  /** @internal */
  protected readonly command: EditorCommandState = injectEditorCommand('review.addComment');
  /** @internal */
  protected readonly paths: readonly string[] | null = ADD_COMMENT_CONTROL?.paths ?? null;
  /** @internal */
  protected readonly shown: Signal<boolean> = computed(
    () => !this.hidden() && this.rail().mounted > 0
  );
  /** @internal */
  protected readonly buttonClass: Signal<string> = computed(() => {
    const base = this.panel ? 'docx-toolbar__more-command' : 'docx-toolbar__button';
    const extra = this.className();
    return extra ? `${base} ${extra}` : base;
  });
  /** @internal */
  protected readonly text: Signal<string> = computed(() =>
    this.label()(ADD_COMMENT_CONTROL?.labelKey ?? 'formattingBar.addComment')
  );
  /** @internal */
  protected readonly reason: Signal<string | null> = computed(() => {
    if (this.command.isEnabled()) return null;
    return this.viewing() ? this.label()('editingMode.viewingHint') : this.command.disabledReason();
  });
  /** @internal */
  protected readonly guard: (event: Event) => void = guardToolbarMousedown;

  /** @internal */
  protected run(): void {
    if (this.rail().requestCommentDraft()) this.toolbar?.closeMore(false);
  }
}
