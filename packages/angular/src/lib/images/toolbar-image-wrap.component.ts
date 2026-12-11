import {
  ChangeDetectionStrategy,
  Component,
  ElementRef,
  computed,
  inject,
  signal,
  untracked,
  viewChild,
  type Signal,
} from '@angular/core';
import type { ImageWrapTarget } from '@docx-editor.dev/core/editor';
import type { TFunction, TranslationKey } from '@docx-editor.dev/core/i18n';
import { injectEditorValueCommand, type EditorValueCommandState } from '../editor-command';
import { injectTranslation } from '../i18n';
import { DocxChromeIconComponent } from '../toolbar/chrome-icon.component';
import { DOCX_TOOLBAR_PLACEMENT, injectToolbarLabel } from '../toolbar/toolbar-context';
import { injectPopupDismiss, popupId } from '../toolbar/toolbar-popup';
import { chromeControlForSlot, guardToolbarMousedown } from '../toolbar/toolbar-registry';

/** One row of the wrap menu. */
interface WrapOption {
  readonly value: ImageWrapTarget;
  readonly labelKey: TranslationKey;
}

const WRAP_OPTIONS: readonly WrapOption[] = [
  { value: 'inline', labelKey: 'imageWrap.menu.inLineWithText' },
  { value: 'square', labelKey: 'imageWrap.square' },
  { value: 'squareLeft', labelKey: 'imageWrap.menu.squareLeft' },
  { value: 'squareRight', labelKey: 'imageWrap.menu.squareRight' },
  { value: 'tight', labelKey: 'imageWrap.tight' },
  { value: 'through', labelKey: 'imageWrap.through' },
  { value: 'topAndBottom', labelKey: 'imageWrap.topAndBottom' },
  { value: 'behind', labelKey: 'imageWrap.behindText' },
  { value: 'inFront', labelKey: 'imageWrap.inFrontOfText' },
];

/**
 * Wrap Text (`image.wrap`): a button that opens a menu of the wrap types for the selected
 * picture. The menu ticks the wrap in force. In the "⋯" panel, the button is a whole row, and the
 * menu opens in the panel, which stays open.
 *
 * @example
 * ```html
 * <div docxToolbarImageWrap></div>
 * ```
 *
 * @public
 */
@Component({
  selector: 'div[docxToolbarImageWrap]',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxChromeIconComponent],
  host: { class: 'docx-toolbar__image-wrap' },
  template: `<button
      #trigger
      type="button"
      data-slot="image.wrap"
      aria-haspopup="menu"
      [class]="triggerClass"
      [disabled]="!command.isEnabled()"
      [attr.data-disabled]="command.isEnabled() ? null : ''"
      [attr.aria-expanded]="open()"
      [attr.aria-controls]="open() ? menuId : null"
      [attr.aria-label]="text()"
      [attr.title]="command.disabledReason() ?? triggerTitle()"
      (mousedown)="guard($event)"
      (click)="open.set(!open())"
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
    @if (open()) {
      <div
        role="menu"
        class="docx-toolbar__image-wrap-menu"
        [id]="menuId"
        [attr.aria-label]="t()('imageWrap.menu.ariaLabel')"
        (mousedown)="$event.stopPropagation()"
      >
        @for (option of options; track option.value) {
          <button
            type="button"
            role="menuitemradio"
            class="docx-toolbar__image-wrap-item"
            [attr.aria-checked]="command.value() === option.value"
            [attr.data-active]="command.value() === option.value ? '' : null"
            (mousedown)="guard($event)"
            (click)="choose(option.value)"
          >
            {{ t()(option.labelKey) }}
          </button>
        }
      </div>
    }`,
})
export class DocxToolbarImageWrapComponent {
  private readonly host: HTMLElement = inject(ElementRef).nativeElement;
  private readonly trigger = viewChild.required<ElementRef<HTMLButtonElement>>('trigger');
  private readonly label = injectToolbarLabel();

  /** @internal */
  protected readonly t: Signal<TFunction> = injectTranslation().t;
  /** @internal */
  protected readonly command: EditorValueCommandState<ImageWrapTarget> =
    injectEditorValueCommand('image.wrap');
  /** @internal */
  protected readonly panel = inject(DOCX_TOOLBAR_PLACEMENT) === 'panel';
  /** @internal */
  protected readonly triggerClass = `${this.panel ? 'docx-toolbar__more-command' : 'docx-toolbar__button'} docx-toolbar__image-wrap-trigger`;
  /** @internal */
  protected readonly options: readonly {
    readonly value: ImageWrapTarget;
    readonly labelKey: TranslationKey;
  }[] = WRAP_OPTIONS;
  /** @internal */
  protected readonly open = signal(false);
  /** @internal */
  protected readonly menuId = popupId('image-wrap');
  /** @internal */
  protected readonly paths = chromeControlForSlot('image.wrap')?.paths ?? null;
  /** @internal */
  protected readonly text = computed(() =>
    this.label()(chromeControlForSlot('image.wrap')?.labelKey ?? 'formattingBar.imageWrap')
  );
  /** The trigger's title names the wrap in force. @internal */
  protected readonly triggerTitle = computed(() => {
    const value = this.command.value();
    const current = WRAP_OPTIONS.find((option) => option.value === value) ?? WRAP_OPTIONS[0]!;
    const t = this.t();
    return t('imageWrap.tooltipPrefix', { label: t(current.labelKey) });
  });
  /** @internal */
  protected readonly guard: (event: Event) => void = guardToolbarMousedown;

  constructor() {
    injectPopupDismiss({
      open: this.open,
      root: () => this.host,
      close: (fromInside) => {
        this.open.set(false);
        if (fromInside) this.trigger().nativeElement.focus();
      },
    });
  }

  /** @internal */
  protected choose(target: ImageWrapTarget): void {
    this.open.set(false);
    if (untracked(this.command.isEnabled)) this.command.execute(target);
  }
}
