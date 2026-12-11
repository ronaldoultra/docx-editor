import { ChangeDetectionStrategy, Component, computed, inject, type Signal } from '@angular/core';
import { injectEditorCommand, type EditorCommandState } from '../editor-command';
import { DocxChromeIconComponent } from '../toolbar/chrome-icon.component';
import { DOCX_TOOLBAR_PLACEMENT, injectToolbarLabel } from '../toolbar/toolbar-context';
import { chromeControlForSlot, guardToolbarMousedown } from '../toolbar/toolbar-registry';
import { injectContentControl, type ContentControlChrome } from './content-control-state';

/**
 * Content control properties (`contentControl.inspector`): a button that opens the inspector of
 * the control at the caret. The root renders the inspector: the `contentControl` popup registry
 * entry, or `<docx-editor-content-control>` in `<docx-editor>`. In the "⋯" panel, the button
 * is a whole row with its label.
 *
 * @example
 * ```html
 * <button docxToolbarContentControlInspector></button>
 * ```
 *
 * @public
 */
@Component({
  selector: 'button[docxToolbarContentControlInspector]',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [DocxChromeIconComponent],
  host: {
    type: 'button',
    'data-slot': 'contentControl.inspector',
    'aria-haspopup': 'dialog',
    '[class.docx-toolbar__button]': '!panel',
    '[class.docx-toolbar__more-command]': 'panel',
    '[disabled]': '!command.isEnabled()',
    '[attr.data-disabled]': "command.isEnabled() ? null : ''",
    '[attr.data-active]': "chrome.inspectorOpen() ? '' : null",
    '[attr.aria-pressed]': 'chrome.inspectorOpen()',
    '[attr.aria-label]': 'text()',
    '[attr.title]': 'command.disabledReason() ?? text()',
    '(mousedown)': 'guard($event)',
    '(click)': 'chrome.openInspector()',
  },
  template: `@if (panel) {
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
    }`,
})
export class DocxToolbarContentControlInspectorComponent {
  private readonly label = injectToolbarLabel();

  /** @internal */
  protected readonly chrome: ContentControlChrome = injectContentControl();
  /** @internal */
  protected readonly command: EditorCommandState = injectEditorCommand('contentControl.inspector');
  /** @internal */
  protected readonly panel = inject(DOCX_TOOLBAR_PLACEMENT) === 'panel';
  /** @internal */
  protected readonly paths = chromeControlForSlot('contentControl.inspector')?.paths ?? null;
  /** @internal */
  protected readonly text: Signal<string> = computed(() =>
    this.label()(
      chromeControlForSlot('contentControl.inspector')?.labelKey ?? 'contentControl.inspector'
    )
  );
  /** @internal */
  protected readonly guard: (event: Event) => void = guardToolbarMousedown;
}
