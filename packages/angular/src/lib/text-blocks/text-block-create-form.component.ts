// The block creation form of `<docx-editor-text-blocks>`: a name, a text, a button that adds the
// typed text as a block, and a button that adds the selected text of the document as a block.
// The form only builds the block. The pane keeps it and emits `blockCreate`, so the host can
// store it.

import {
  ChangeDetectionStrategy,
  Component,
  computed,
  input,
  output,
  signal,
  type Signal,
} from '@angular/core';
import { injectDocxEditor } from '../context';
import type { DocxEditorTranslate } from '../root.directive';
import { newTextBlockId, textBlockFromSelection, type DocxTextBlock } from './text-block-insert';

/**
 * The block creation form of the text-blocks pane.
 * @internal
 */
@Component({
  selector: 'docx-editor-text-block-create-form',
  changeDetection: ChangeDetectionStrategy.OnPush,
  styles: `
    :host {
      display: flex;
      flex-direction: column;
      flex: none;
      gap: 6px;
      box-sizing: border-box;
      padding: 6px;
      border: 1px solid var(--doc-border);
      border-radius: 6px;
      background: var(--doc-bg-input);
      font-size: 12px;
      color: var(--doc-text-muted);
    }

    .docx-text-blocks__create-title {
      margin: 0;
      font-weight: 600;
      color: var(--doc-text);
    }

    label {
      display: flex;
      flex-direction: column;
      gap: 2px;
    }

    input,
    textarea {
      box-sizing: border-box;
      inline-size: 100%;
      padding: 4px 6px;
      border: 1px solid var(--doc-border);
      border-radius: 4px;
      background: var(--doc-bg);
      color: var(--doc-text);
      font: inherit;
    }

    textarea {
      resize: vertical;
      min-block-size: 48px;
    }

    .docx-text-blocks__create-actions {
      display: flex;
      flex-wrap: wrap;
      gap: 6px;
    }

    button {
      flex: 1;
      padding: 4px 6px;
      border: 1px solid var(--doc-border);
      border-radius: 4px;
      background: var(--doc-bg);
      color: var(--doc-text);
      font: inherit;
      cursor: pointer;
    }

    button:hover:not(:disabled) {
      background: var(--doc-bg-hover);
    }

    button:disabled {
      cursor: not-allowed;
      opacity: 0.5;
    }

    input:focus-visible,
    textarea:focus-visible,
    button:focus-visible {
      outline: 2px solid var(--doc-primary);
    }

    .docx-text-blocks__create-status {
      margin: 0;
      color: var(--doc-text-subtle);
    }
  `,
  template: `
    <p
      class="docx-text-blocks__create-title"
      [textContent]="label()('textBlocks.create.title')"
    ></p>
    <label>
      <span [textContent]="label()('textBlocks.create.name')"></span>
      <input
        type="text"
        data-docx-text-blocks-create="name"
        [value]="name()"
        (input)="name.set($any($event.target).value)"
      />
    </label>
    <label>
      <span [textContent]="label()('textBlocks.create.text')"></span>
      <textarea
        rows="3"
        data-docx-text-blocks-create="text"
        [value]="text()"
        (input)="text.set($any($event.target).value)"
      ></textarea>
    </label>
    <div class="docx-text-blocks__create-actions">
      <button
        type="button"
        data-docx-text-blocks-create="add"
        [disabled]="!canAdd()"
        [textContent]="label()('textBlocks.create.add')"
        (click)="add()"
      ></button>
      <button
        type="button"
        data-docx-text-blocks-create="fromSelection"
        [disabled]="!editor()"
        [textContent]="label()('textBlocks.create.fromSelection')"
        (mousedown)="$event.preventDefault()"
        (click)="capture()"
      ></button>
    </div>
    @if (status(); as message) {
      <p
        class="docx-text-blocks__create-status"
        role="status"
        data-docx-text-blocks-create="status"
        [textContent]="message"
      ></p>
    }
  `,
})
export class DocxTextBlockCreateFormComponent {
  /** The pane translator. */
  readonly label = input.required<DocxEditorTranslate>();
  /** Emits each new block. */
  readonly create = output<DocxTextBlock>();

  /** @internal */
  protected readonly editor = injectDocxEditor();
  /** @internal */
  protected readonly name = signal('');
  /** @internal */
  protected readonly text = signal('');
  /** @internal */
  protected readonly status = signal('');
  /** @internal */
  protected readonly canAdd: Signal<boolean> = computed(
    () => this.name().trim() !== '' && this.text().trim() !== ''
  );

  private selections = 0;

  /** Add the typed name and text as a block. @internal */
  protected add(): void {
    const name = this.name().trim();
    const text = this.text().trim();
    if (!name || !text) return;
    this.emit({ id: newTextBlockId(), name, text, category: this.category() });
    this.text.set('');
  }

  /** Add the selected text of the document as a block. @internal */
  protected capture(): void {
    const editor = this.editor();
    if (!editor) return;
    const typed = this.name().trim();
    const name =
      typed || this.label()('textBlocks.create.defaultName', { number: this.selections + 1 });
    const block = textBlockFromSelection(editor, name, { category: this.category() });
    if (!block) {
      this.status.set(this.label()('textBlocks.create.selectionEmpty'));
      return;
    }
    if (!typed) this.selections += 1;
    this.emit(block);
  }

  private category(): string {
    return this.label()('textBlocks.create.category');
  }

  private emit(block: DocxTextBlock): void {
    this.name.set('');
    this.status.set(this.label()('textBlocks.create.added', { name: block.name }));
    this.create.emit(block);
  }
}
