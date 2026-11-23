import {
  ChangeDetectionStrategy,
  Component,
  computed,
  inject,
  untracked,
  type Signal,
} from '@angular/core';
import type { EditorSnapshot } from '@docx-editor.dev/core/contracts/editor';
import { injectDialogHost } from '../dialog/dialog-host';
import { injectEditorCommand, type EditorCommandState } from '../editor-command';
import { injectEditorState } from '../editor-state';
import { injectDocxEditorPopups } from '../popups/popup-config';
import { DocxChromeIconComponent } from '../toolbar/chrome-icon.component';
import { DOCX_TOOLBAR_PLACEMENT, injectToolbarLabel } from '../toolbar/toolbar-context';
import { chromeControlForSlot, guardToolbarMousedown } from '../toolbar/toolbar-registry';
import { injectImageInsert } from './image-insert';

const hasImage = (snapshot: EditorSnapshot) => snapshot.image !== null;

/**
 * The template of a picture part's trigger: the registry icon in the bar, and the icon with the
 * label as a "⋯" panel row. Your content replaces the icon in the bar.
 */
const TRIGGER_TEMPLATE = `@if (panel) {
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
  }`;

/**
 * Insert Picture (`image.insert`): a button that opens the file picker of the root's picture
 * insert. The engine decides whether the button is enabled: an inserted picture needs a caret,
 * not a selected picture. In the "⋯" panel, the button is a whole row with its label.
 *
 * @example
 * ```html
 * <button docxToolbarImageInsert></button>
 * ```
 *
 * @public
 */
@Component({
  selector: 'button[docxToolbarImageInsert]',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxChromeIconComponent],
  host: {
    type: 'button',
    'data-slot': 'image.insert',
    '[class.docx-toolbar__button]': '!panel',
    '[class.docx-toolbar__more-command]': 'panel',
    '[disabled]': '!enabled()',
    '[attr.data-disabled]': "enabled() ? null : ''",
    '[attr.aria-label]': 'text()',
    '[attr.title]': 'reason() ?? text()',
    '(mousedown)': 'guard($event)',
    '(click)': 'pick()',
  },
  template: TRIGGER_TEMPLATE,
})
export class DocxToolbarImageInsertComponent {
  private readonly insert = injectImageInsert();
  private readonly label = injectToolbarLabel();

  /** @internal */
  protected readonly panel = inject(DOCX_TOOLBAR_PLACEMENT) === 'panel';
  /** @internal */
  protected readonly paths = chromeControlForSlot('image.insert')?.paths ?? null;
  /** @internal */
  protected readonly text = computed(() =>
    this.label()(chromeControlForSlot('image.insert')?.labelKey ?? 'toolbar.image')
  );
  /** Outside a root, the button renders disabled. @internal */
  protected readonly enabled: Signal<boolean> = computed(() => !!this.insert?.isEnabled());
  /** @internal */
  protected readonly reason: Signal<string | null> = computed(
    () => this.insert?.disabledReason() ?? null
  );
  /** @internal */
  protected readonly guard: (event: Event) => void = guardToolbarMousedown;

  /** @internal */
  protected pick(): void {
    this.insert?.openFilePicker();
  }
}

/**
 * Picture properties (`image.properties`): a button that opens the properties dialog of the
 * selected picture. The root renders the dialog: the `imageProperties` popup registry entry,
 * or `<docx-editor-image-properties-dialog>`. A `false` entry opens nothing.
 *
 * @example
 * ```html
 * <button docxToolbarImageProperties></button>
 * ```
 *
 * @public
 */
@Component({
  selector: 'button[docxToolbarImageProperties]',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxChromeIconComponent],
  host: {
    type: 'button',
    'data-slot': 'image.properties',
    'aria-haspopup': 'dialog',
    '[class.docx-toolbar__button]': '!panel',
    '[class.docx-toolbar__more-command]': 'panel',
    '[disabled]': '!enabled()',
    '[attr.data-disabled]': "enabled() ? null : ''",
    '[attr.aria-label]': 'text()',
    '[attr.title]': 'reason() ?? text()',
    '(mousedown)': 'guard($event)',
    '(click)': 'openDialog()',
  },
  template: TRIGGER_TEMPLATE,
})
export class DocxToolbarImagePropertiesComponent {
  private readonly label = injectToolbarLabel();
  private readonly dialogs = injectDialogHost();
  private readonly popups = injectDocxEditorPopups();
  private readonly selected = injectEditorState(hasImage);
  private readonly command: EditorCommandState = injectEditorCommand('image.properties');

  /** @internal */
  protected readonly panel = inject(DOCX_TOOLBAR_PLACEMENT) === 'panel';
  /** @internal */
  protected readonly paths = chromeControlForSlot('image.properties')?.paths ?? null;
  /** @internal */
  protected readonly text = computed(() => this.label()('formattingBar.imagePropertiesShortcut'));
  /** The dialog edits the selected picture, so the button needs one. @internal */
  protected readonly enabled = computed(
    () => this.selected() && this.command.isEnabled() && !!this.dialogs
  );
  /** @internal */
  protected readonly reason = computed(() =>
    this.selected() ? this.command.disabledReason() : null
  );
  /** @internal */
  protected readonly guard: (event: Event) => void = guardToolbarMousedown;

  /** @internal */
  protected openDialog(): void {
    if (!untracked(this.enabled) || untracked(this.popups).imageProperties === false) return;
    this.dialogs?.open('imageProperties');
  }
}
