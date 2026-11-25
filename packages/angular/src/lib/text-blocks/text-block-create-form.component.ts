// The block creation form of `<docx-editor-text-blocks>`. Collapsed, it is one row: a button that
// opens the form and a button that adds the selected text of the document as a block. Open, it
// shows a name, a text, "Cancel" and "Add". Escape closes it, Ctrl+Enter in the text adds.
// The form only builds the block. The pane keeps it and emits `blockCreate`, so the host can
// store it.

import {
  afterNextRender,
  ChangeDetectionStrategy,
  Component,
  computed,
  ElementRef,
  inject,
  Injector,
  input,
  output,
  signal,
  type Signal,
  viewChild,
} from '@angular/core';
import { injectDocxEditor } from '../context';
import { DocxChromeIconComponent } from '../toolbar/chrome-icon.component';
import type { DocxEditorTranslate } from '../root.directive';
import { newTextBlockId, textBlockFromSelection, type DocxTextBlock } from './text-block-insert';

/**
 * The block creation form of the text-blocks pane.
 * @internal
 */
@Component({
  selector: 'docx-editor-text-block-create-form',
  imports: [DocxChromeIconComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  host: {
    '[attr.data-expanded]': 'expanded()',
    '(keydown.escape)': 'collapse()',
  },
  styles: `
    :host {
      display: flex;
      flex-direction: column;
      flex: none;
      gap: 6px;
      box-sizing: border-box;
      padding-block-start: 8px;
      border-block-start: 1px solid var(--doc-border);
      font-size: 12px;
      color: var(--doc-text-muted);
    }

    :host([data-expanded='true']) {
      padding: 8px;
      border: 1px solid var(--doc-border);
      border-radius: 6px;
      background: var(--doc-bg-input);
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
      field-sizing: content;
      min-block-size: 2.5em;
      max-block-size: 10em;
    }

    .docx-text-blocks__create-actions {
      display: flex;
      gap: 6px;
    }

    button {
      display: inline-flex;
      flex: 1;
      align-items: center;
      justify-content: center;
      gap: 4px;
      min-inline-size: 0;
      padding: 4px 6px;
      border: 1px solid var(--doc-border);
      border-radius: 4px;
      background: var(--doc-bg);
      color: var(--doc-text);
      font: inherit;
      white-space: nowrap;
      cursor: pointer;
    }

    button:hover:not(:disabled) {
      background: var(--doc-bg-hover);
    }

    button[data-docx-text-blocks-create='add'] {
      border-color: var(--doc-primary);
      background: var(--doc-primary);
      color: var(--doc-on-primary);
    }

    button[data-docx-text-blocks-create='add']:hover:not(:disabled) {
      background: var(--doc-primary-hover);
    }

    button:disabled {
      cursor: not-allowed;
      opacity: 0.5;
    }

    svg {
      flex: none;
      inline-size: 16px;
      block-size: 16px;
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
    @if (expanded()) {
      <input
        #nameField
        type="text"
        data-docx-text-blocks-create="name"
        [attr.aria-label]="label()('textBlocks.create.name')"
        [placeholder]="label()('textBlocks.create.name')"
        [value]="name()"
        (input)="name.set($any($event.target).value)"
      />
      <textarea
        rows="2"
        data-docx-text-blocks-create="text"
        [attr.aria-label]="label()('textBlocks.create.text')"
        [placeholder]="label()('textBlocks.create.text')"
        [value]="text()"
        (input)="text.set($any($event.target).value)"
        (keydown.control.enter)="add()"
        (keydown.meta.enter)="add()"
      ></textarea>
      <div class="docx-text-blocks__create-actions">
        <button
          type="button"
          data-docx-text-blocks-create="cancel"
          [textContent]="label()('common.cancel')"
          (click)="collapse()"
        ></button>
        <button
          type="button"
          data-docx-text-blocks-create="add"
          [disabled]="!canAdd()"
          [textContent]="label()('textBlocks.create.add')"
          (click)="add()"
        ></button>
      </div>
    } @else {
      <div class="docx-text-blocks__create-actions">
        <button
          type="button"
          data-docx-text-blocks-create="open"
          [attr.aria-label]="label()('textBlocks.create.title')"
          (click)="expand()"
        >
          <svg [docxChromeIcon]="addIcon"></svg>
          <span [textContent]="label()('textBlocks.create.title')"></span>
        </button>
        <button
          type="button"
          data-docx-text-blocks-create="fromSelection"
          [disabled]="!editor()"
          [textContent]="label()('textBlocks.create.fromSelection')"
          (mousedown)="$event.preventDefault()"
          (click)="capture()"
        ></button>
      </div>
    }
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
  /** Material Symbols `add`. @internal */
  protected readonly addIcon: readonly string[] = [
    'M440-440H200v-80h240v-240h80v240h240v80H520v240h-80v-240Z',
  ];
  /** Whether the form fields show. @internal */
  protected readonly expanded = signal(false);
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
  private readonly injector = inject(Injector);
  private readonly nameField = viewChild<ElementRef<HTMLInputElement>>('nameField');

  /** Show the form fields and focus the name. @internal */
  protected expand(): void {
    this.status.set('');
    this.expanded.set(true);
    afterNextRender(() => this.nameField()?.nativeElement.focus(), { injector: this.injector });
  }

  /** Hide the form fields and clear the draft. @internal */
  protected collapse(): void {
    this.expanded.set(false);
    this.name.set('');
    this.text.set('');
  }

  /** Add the typed name and text as a block. @internal */
  protected add(): void {
    const name = this.name().trim();
    const text = this.text().trim();
    if (!name || !text) return;
    this.emit({ id: newTextBlockId(), name, text, category: this.category() });
    this.collapse();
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
