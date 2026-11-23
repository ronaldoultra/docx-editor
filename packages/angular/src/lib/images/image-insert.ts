import {
  Injectable,
  NgZone,
  computed,
  inject,
  signal,
  untracked,
  type Signal,
} from '@angular/core';
import {
  editorHostDocument,
  executeImageCommand,
  toolbarCommandState,
  type EditorPointPosition,
} from '@docx-editor.dev/core/editor';
import { localizeDisabledReason, type TranslationKey } from '@docx-editor.dev/core/i18n';
import { injectDocxEditor } from '../context';
import { injectEditorState } from '../editor-state';
import { injectTranslation } from '../i18n';
import { normalizeImageBytes } from './normalize-image';

/** The file types that the picker offers. @internal */
export const IMAGE_INSERT_ACCEPT = 'image/png,image/jpeg,image/gif';

/**
 * The picture insert of one editor root: the file picker, paste and drop of picture files, and
 * the refusal message.
 *
 * Each file goes through {@link normalizeImageBytes} and then the engine's `insertImage`. A
 * refused file shows an editor dialog, never a browser alert, because an alert stops every
 * script on the page. The popup registry entry `imageInsertError` replaces the dialog, and
 * `false` shows nothing.
 *
 * The root provides it. Inject it in chrome of your own to open the picker:
 *
 * @example
 * ```ts
 * private readonly insert = inject(DocxImageInsert);
 * pick(): void {
 *   this.insert.openFilePicker();
 * }
 * ```
 *
 * @public
 */
@Injectable()
export class DocxImageInsert {
  private readonly editor = injectDocxEditor();
  private readonly zone = inject(NgZone);
  private readonly translation = injectTranslation();
  private readonly refusalSignal = signal<string | null>(null);
  private readonly state = injectEditorState(
    (_snapshot) => {
      const editor = untracked(this.editor);
      // Outside the reactive context: a read can flush pending input.
      return untracked(() => toolbarCommandState(editor, 'image.insert'));
    },
    (a, b) => a.enabled === b.enabled && a.disabledReason === b.disabledReason
  );
  private busy = false;
  private input: HTMLInputElement | null = null;
  /** A picker made in a pop-out window's document, until it reports a choice or a cancel. */
  private strayPicker: HTMLInputElement | null = null;

  /** True when the engine can insert a picture at the caret. */
  readonly isEnabled: Signal<boolean> = computed(() => this.state().enabled);
  /** The translated reason when the insert is disabled, otherwise `null`. */
  readonly disabledReason: Signal<string | null> = computed(() =>
    localizeDisabledReason(this.state().disabledReason, this.translation.t())
  );
  /** The translated reason of the last refusal, while its message shows, otherwise `null`. */
  readonly refusal: Signal<string | null> = this.refusalSignal.asReadonly();

  /** Close the refusal message. */
  closeRefusal(): void {
    this.refusalSignal.set(null);
  }

  /**
   * Open the file picker. The picker opens only while the engine can insert a picture. When the
   * editor is in another window, the picker opens in that window.
   */
  openFilePicker(): void {
    if (!untracked(this.isEnabled)) return;
    const editor = untracked(this.editor);
    const hostDocument = editor ? editorHostDocument(editor) : null;
    const input = this.input;
    if (input && (!hostDocument || input.ownerDocument === hostDocument)) {
      input.click();
      return;
    }
    if (!hostDocument) return;
    // A file picker opens only from an input in the window that the user clicked in, so the
    // input is made there and removed when it answers.
    this.strayPicker?.remove();
    const picker = hostDocument.createElement('input');
    picker.type = 'file';
    picker.accept = IMAGE_INSERT_ACCEPT;
    picker.hidden = true;
    picker.tabIndex = -1;
    picker.setAttribute('aria-hidden', 'true');
    const done = () => {
      picker.remove();
      if (this.strayPicker === picker) this.strayPicker = null;
    };
    picker.addEventListener(
      'change',
      () => void this.insertFromFileList(picker.files).finally(done),
      { once: true }
    );
    picker.addEventListener('cancel', done, { once: true });
    hostDocument.body.append(picker);
    this.strayPicker = picker;
    picker.click();
  }

  /**
   * Insert the first file of `files`. Pass `at`, the result of `positionAtPoint`, to keep a drop
   * position while the file is read.
   */
  async insertFromFileList(
    files: FileList | readonly File[] | null | undefined,
    at?: EditorPointPosition
  ): Promise<void> {
    const file = files?.[0];
    if (!file) return;
    let buffer: ArrayBuffer;
    try {
      buffer = await file.arrayBuffer();
    } catch {
      this.refuse('imageInsert.errors.refused');
      return;
    }
    await this.insertBytes(new Uint8Array(buffer), at);
  }

  /** Insert the first picture file of a paste or a drop. */
  async insertFromDataTransfer(data: DataTransfer | null, at?: EditorPointPosition): Promise<void> {
    if (!data) return;
    const file = [...data.files].find((candidate) => candidate.type.startsWith('image/'));
    if (file) {
      await this.insertFromFileList([file], at);
      return;
    }
    for (const item of data.items) {
      if (item.kind !== 'file' || !item.type.startsWith('image/')) continue;
      const blob = item.getAsFile();
      if (!blob) continue;
      await this.insertFromFileList([blob], at);
      return;
    }
  }

  /** Set the packaged file input, or `null` to remove it. @internal */
  registerInput(input: HTMLInputElement | null): void {
    this.input = input;
  }

  private async insertBytes(bytes: Uint8Array, at?: EditorPointPosition): Promise<void> {
    const editor = untracked(this.editor);
    if (!editor) return;
    if (this.busy) {
      this.refuse('imageInsert.errors.refused');
      return;
    }
    const normalized = normalizeImageBytes(bytes);
    if (!normalized.ok) {
      this.refuse(normalized.reasonKey);
      return;
    }
    const command = {
      type: 'insertImage' as const,
      data: normalized.bytes,
      mime: normalized.mime,
      widthPoints: normalized.widthPoints,
      heightPoints: normalized.heightPoints,
      ...(at ? { at } : {}),
    };
    // `executeImageCommand` applies the same checks and reports a refusal to diagnostics.
    this.busy = true;
    try {
      const result = await this.zone.runOutsideAngular(() => executeImageCommand(editor, command));
      if (!result.ok) {
        const t = untracked(this.translation.t);
        this.refusalSignal.set(
          localizeDisabledReason(readableReason(result.reason) ?? null, t) ??
            t('imageInsert.errors.refused')
        );
      } else if (!at) {
        this.zone.runOutsideAngular(() => editor.focus());
      }
    } finally {
      this.busy = false;
    }
  }

  private refuse(key: string): void {
    this.refusalSignal.set(untracked(this.translation.t)(key as TranslationKey));
  }
}

/** The picture insert of the enclosing root, or `null` outside a root. @public */
export function injectImageInsert(): DocxImageInsert | null {
  return inject(DocxImageInsert, { optional: true });
}

/** A reason written for people, or `undefined` for a bare code such as `invalid-range`. */
function readableReason(reason: string | undefined): string | undefined {
  return reason && /\s/.test(reason) ? reason : undefined;
}
