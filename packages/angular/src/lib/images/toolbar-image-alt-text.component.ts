import {
  ChangeDetectionStrategy,
  Component,
  ElementRef,
  booleanAttribute,
  computed,
  effect,
  inject,
  input,
  signal,
  untracked,
  viewChild,
  type Signal,
} from '@angular/core';
import type { TFunction } from '@docx-editor.dev/core/i18n';
import { injectEditorValueCommand, type EditorValueCommandState } from '../editor-command';
import { injectTranslation } from '../i18n';
import {
  injectDocxEditorPopups,
  type DocxEditorPopup,
  type DocxEditorPopups,
} from '../popups/popup-config';
import { DocxPopupOutletComponent } from '../popups/popup-outlet.component';
import { DOCX_TOOLBAR_PLACEMENT, injectToolbarLabel } from '../toolbar/toolbar-context';
import { injectPopupDismiss, popupId } from '../toolbar/toolbar-popup';
import { chromeControlForSlot, guardToolbarMousedown } from '../toolbar/toolbar-registry';

/**
 * The packaged description popup of the selected picture. The `image.altText` toolbar button
 * renders it with the draft and the actions. Give your own component as the `imageAltText`
 * popup registry entry to replace it: it gets the same inputs.
 *
 * @public
 */
@Component({
  selector: 'docx-editor-image-alt-text-popup',
  changeDetection: ChangeDetectionStrategy.OnPush,
  host: { style: 'display: contents' },
  template: `<div
    role="dialog"
    [id]="panelId()"
    [class]="'docx-toolbar__alt-text-panel' + (className() ? ' ' + className() : '')"
    [attr.aria-label]="t()('imageAltText.panelTitle')"
    (mousedown)="$event.stopPropagation()"
  >
    <label class="docx-dialog__label" [for]="panelId() + '-description'">
      {{ t()('imageAltText.description') }}
    </label>
    <textarea
      class="docx-dialog__textarea"
      [id]="panelId() + '-description'"
      [value]="value()"
      [placeholder]="t()('dialogs.imageProperties.altTextPlaceholder')"
      (input)="valueChangeHandler()?.($any($event.target).value)"
    ></textarea>
    <div class="docx-dialog__footer">
      <button type="button" class="docx-dialog__button" (click)="closeHandler()?.()">
        {{ t()('common.cancel') }}
      </button>
      <button
        type="button"
        class="docx-dialog__button docx-dialog__button--primary"
        [disabled]="!enabled()"
        (click)="applyHandler()?.()"
      >
        {{ t()('common.apply') }}
      </button>
    </div>
  </div>`,
})
export class DocxEditorImageAltTextPopupComponent {
  /** The id of the popup element, which the trigger's `aria-controls` names. */
  readonly panelId = input.required<string>();
  /** The description draft. */
  readonly value = input('');
  /** Called with the new draft on each input. */
  readonly valueChangeHandler = input<((value: string) => void) | undefined>(undefined);
  /** Called on Apply. */
  readonly applyHandler = input<(() => void) | undefined>(undefined);
  /** Called on Cancel. */
  readonly closeHandler = input<(() => void) | undefined>(undefined);
  /** False while the engine cannot set the description. */
  readonly enabled = input(true, { transform: booleanAttribute });
  /** Classes for the popup element. */
  readonly className = input<string | undefined>(undefined);

  /** @internal */
  protected readonly t: Signal<TFunction> = injectTranslation().t;
}

/**
 * Alt Text (`image.altText`): a button that opens a popup to edit the description of the
 * selected picture. Apply sets the description in one engine command. In the bar, the button
 * shows its label as text; in the "⋯" panel, it is a whole row.
 *
 * @example
 * ```html
 * <div docxToolbarImageAltText></div>
 * ```
 *
 * @public
 */
@Component({
  selector: 'div[docxToolbarImageAltText]',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxPopupOutletComponent, DocxEditorImageAltTextPopupComponent],
  host: { class: 'docx-toolbar__alt-text' },
  template: `<button
      #trigger
      type="button"
      data-slot="image.altText"
      aria-haspopup="dialog"
      [class]="triggerClass"
      [disabled]="!command.isEnabled()"
      [attr.data-disabled]="command.isEnabled() ? null : ''"
      [attr.aria-expanded]="shown()"
      [attr.aria-controls]="shown() ? panelId : null"
      [attr.aria-label]="text()"
      [attr.title]="command.disabledReason() ?? text()"
      (mousedown)="guard($event)"
      (click)="toggle()"
    >
      @if (panel) {
        <span class="docx-toolbar__more-command-icon" aria-hidden="true"></span>
        <span class="docx-toolbar__more-command-label">{{ text() }}</span>
      } @else {
        <ng-content>{{ text() }}</ng-content>
      }
    </button>
    @if (shown()) {
      @if (entry(); as popup) {
        <docx-popup-outlet [entry]="popup" [inputs]="popupInputs()" />
      } @else {
        <docx-editor-image-alt-text-popup
          [panelId]="panelId"
          [value]="draft()"
          [valueChangeHandler]="setDraft"
          [applyHandler]="apply"
          [closeHandler]="close"
          [enabled]="command.isEnabled()"
        />
      }
    }`,
})
export class DocxToolbarImageAltTextComponent {
  private readonly host: HTMLElement = inject(ElementRef).nativeElement;
  private readonly trigger = viewChild.required<ElementRef<HTMLButtonElement>>('trigger');
  private readonly label = injectToolbarLabel();
  private readonly popups: Signal<DocxEditorPopups> = injectDocxEditorPopups();

  /** @internal */
  protected readonly command: EditorValueCommandState<string> =
    injectEditorValueCommand('image.altText');
  /** @internal */
  protected readonly panel = inject(DOCX_TOOLBAR_PLACEMENT) === 'panel';
  /** @internal */
  protected readonly triggerClass = `${this.panel ? 'docx-toolbar__more-command' : 'docx-toolbar__button'} docx-toolbar__alt-text-trigger`;
  /** @internal */
  protected readonly panelId = popupId('image-alt');
  /** @internal */
  protected readonly open = signal(false);
  /** A `false` registry entry opens nothing. @internal */
  protected readonly shown = computed(() => this.open() && this.popups().imageAltText !== false);
  /** @internal */
  protected readonly draft = signal('');
  /** @internal */
  protected readonly text = computed(() =>
    this.label()(chromeControlForSlot('image.altText')?.labelKey ?? 'formattingBar.altText')
  );
  /** @internal */
  protected readonly entry: Signal<DocxEditorPopup<object> | undefined> = computed(() => {
    const entry = this.popups().imageAltText;
    return entry === false ? undefined : entry;
  });
  /** @internal */
  protected readonly setDraft = (value: string): void => this.draft.set(value);
  /** @internal */
  protected readonly close = (): void => this.open.set(false);
  /** Apply the draft as the description, in one command. @internal */
  protected readonly apply = (): void => {
    this.command.execute(untracked(this.draft));
    this.open.set(false);
  };
  /** The inputs of a registry popup. @internal */
  protected readonly popupInputs = computed(() => ({
    panelId: this.panelId,
    value: this.draft(),
    valueChangeHandler: this.setDraft,
    applyHandler: this.apply,
    closeHandler: this.close,
    enabled: this.command.isEnabled(),
  }));
  /** @internal */
  protected readonly guard: (event: Event) => void = guardToolbarMousedown;

  constructor() {
    // Each open, and each new description while open, starts the draft from the picture.
    effect(() => {
      if (!this.open()) return;
      const value = this.command.value() ?? '';
      untracked(() => this.draft.set(value));
    });
    injectPopupDismiss({
      open: this.shown,
      root: () => this.host,
      close: (fromInside) => {
        this.open.set(false);
        if (fromInside) this.trigger().nativeElement.focus();
      },
    });
  }

  /** @internal */
  protected toggle(): void {
    if (untracked(this.popups).imageAltText === false) return;
    this.open.update((open) => !open);
  }
}
