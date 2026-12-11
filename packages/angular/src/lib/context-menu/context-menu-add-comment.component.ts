import { ChangeDetectionStrategy, Component, computed, inject, type Signal } from '@angular/core';
import { injectEditorCommand, type EditorCommandState } from '../editor-command';
import { injectEditorState } from '../editor-state';
import { DocxMenuRowComponent } from '../menu/menu-row.component';
import { injectMenuLabel } from '../menu/menu-state';
import { injectReviewRailRegistry } from '../review/review-rail';
import { chromeControlForSlot } from '../toolbar/toolbar-registry';
import { DocxContextMenuState } from './context-menu-state';

const ADD_COMMENT_PATHS: readonly string[] | null =
  chromeControlForSlot('review.addComment')?.paths ?? null;

/**
 * The Add comment row of the context menu. It uses the `review.addComment` slot, so its enabled
 * state and its reason come from `toolbarCommandState`. The row needs a registered review column
 * to open the draft, so without one it renders nothing, whatever the engine answers. In viewing
 * mode, the reason is the editing mode hint, as on the mode control.
 *
 * @internal
 */
@Component({
  selector: 'docx-context-menu-add-comment',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxMenuRowComponent],
  host: { style: 'display: contents' },
  template: `@if (shown()) {
    <button
      docxMenuRow="review.addComment"
      [icon]="paths"
      [disabled]="!command.isEnabled()"
      [reason]="reason()"
      (activate)="run()"
    >
      {{ label()('comments.addComment') }}
    </button>
  }`,
})
export class DocxContextMenuAddCommentComponent {
  private readonly menu = inject(DocxContextMenuState);
  private readonly rail = injectReviewRailRegistry();
  private readonly viewing = injectEditorState((snapshot) => snapshot.editingMode === 'viewing');

  /** @internal */
  protected readonly label: Signal<(key: string) => string> = injectMenuLabel();
  /** @internal */
  protected readonly command: EditorCommandState = injectEditorCommand('review.addComment');
  /** @internal */
  protected readonly paths: readonly string[] | null = ADD_COMMENT_PATHS;
  /** A column registered through `register`, not a gutter claim alone. @internal */
  protected readonly shown: Signal<boolean> = computed(() => this.rail().mounted > 0);
  /** @internal */
  protected readonly reason: Signal<string | null> = computed(() => {
    if (this.command.isEnabled()) return null;
    return this.viewing() ? this.label()('editingMode.viewingHint') : this.command.disabledReason();
  });

  /** @internal */
  protected run(): void {
    if (!this.rail().requestCommentDraft()) return;
    this.menu.close(false);
  }
}
