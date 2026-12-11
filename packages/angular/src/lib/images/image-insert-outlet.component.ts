import {
  ChangeDetectionStrategy,
  Component,
  DestroyRef,
  ElementRef,
  computed,
  inject,
  viewChild,
  effect,
  type Signal,
} from '@angular/core';
import {
  injectDocxEditorPopups,
  type DocxEditorPopup,
  type DocxEditorPopups,
} from '../popups/popup-config';
import { DocxPopupOutletComponent } from '../popups/popup-outlet.component';
import { DocxEditorImageInsertErrorDialogComponent } from './image-insert-error-dialog.component';
import { IMAGE_INSERT_ACCEPT, injectImageInsert } from './image-insert';

/**
 * The packaged file input of the root's picture insert, and its refusal message: the
 * `imageInsertError` registry entry, or the packaged dialog. The content renders it.
 *
 * @internal
 */
@Component({
  selector: 'docx-image-insert-outlet',
  imports: [DocxPopupOutletComponent, DocxEditorImageInsertErrorDialogComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  host: { style: 'display: contents' },
  template: `
    @if (insert) {
      <input
        #input
        type="file"
        class="docx-image-insert__input"
        tabindex="-1"
        aria-hidden="true"
        [accept]="accept"
        (change)="onChange($event)"
        (mousedown)="$event.stopPropagation()"
      />
      @if (insert.refusal(); as message) {
        @if (entry() !== undefined) {
          <docx-popup-outlet [entry]="entry()" [inputs]="{ message, closeHandler }" />
        } @else {
          <docx-editor-image-insert-error-dialog [message]="message" (closed)="closeHandler()" />
        }
      }
    }
  `,
})
export class DocxImageInsertOutletComponent {
  /** @internal */
  protected readonly insert = injectImageInsert();
  /** @internal */
  protected readonly accept = IMAGE_INSERT_ACCEPT;
  private readonly popups: Signal<DocxEditorPopups> = injectDocxEditorPopups();
  private readonly input = viewChild<ElementRef<HTMLInputElement>>('input');

  /** The registry entry, or `undefined` for the packaged dialog. @internal */
  protected readonly entry: Signal<DocxEditorPopup<object> | undefined> = computed(
    () => this.popups().imageInsertError
  );
  /** @internal */
  protected readonly closeHandler = (): void => this.insert?.closeRefusal();

  constructor() {
    effect(() => this.insert?.registerInput(this.input()?.nativeElement ?? null));
    inject(DestroyRef).onDestroy(() => this.insert?.registerInput(null));
  }

  /** @internal */
  protected async onChange(event: Event): Promise<void> {
    const input = event.currentTarget as HTMLInputElement;
    await this.insert?.insertFromFileList(input.files);
    input.value = '';
  }
}
