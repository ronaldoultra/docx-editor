import { ChangeDetectionStrategy, Component, computed, inject, type Signal } from '@angular/core';
import { DocxEditorExportDialogComponent } from '../export/export-dialog.component';
import type { DocxEditorPopups } from '../popups/popup-config';
import { DocxPopupOutletComponent } from '../popups/popup-outlet.component';
import { DocxEditorPrintDialogComponent } from '../print/print-dialog.component';
import { DocxMenuFileActions } from './menu-file-actions';
import type { MenuExportState } from './menu-export';
import type { MenuPrintState } from './menu-print';

/**
 * The popups of File › Export and File › Print: the `export` and `print` registry entries, or
 * the packaged dialogs. A `false` entry shows nothing.
 *
 * @internal
 */
@Component({
  selector: 'docx-menu-file-popups',
  imports: [
    DocxPopupOutletComponent,
    DocxEditorExportDialogComponent,
    DocxEditorPrintDialogComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  host: { style: 'display: contents' },
  template: `
    @if (exportState.visible() && popups().export !== false) {
      @if (popups().export; as popup) {
        <docx-popup-outlet
          [entry]="popup"
          [inputs]="exportInputs()"
          [session]="exportState.session()"
        />
      } @else {
        <docx-editor-export-dialog
          [format]="exportState.format()"
          [pending]="exportState.pending()"
          [error]="exportState.error()"
          [closeHandler]="exportState.dismiss"
        />
      }
    }
    @if (printState.visible() && popups().print !== false) {
      @if (popups().print; as popup) {
        <docx-popup-outlet
          [entry]="popup"
          [inputs]="printInputs()"
          [session]="printState.session()"
        />
      } @else {
        <docx-editor-print-dialog
          [pending]="printState.pending()"
          [error]="printState.error()"
          [url]="printState.url()"
          [choosing]="printState.choosing()"
          [settings]="printState.settings()"
          [closeHandler]="printState.close"
          [settingsChangeHandler]="printState.changeSettings"
          [printHandler]="printState.confirm"
        />
      }
    }
  `,
})
export class DocxMenuFilePopupsComponent {
  private readonly actions = inject(DocxMenuFileActions);

  /** @internal */
  protected readonly exportState: MenuExportState = this.actions.exportState;
  /** @internal */
  protected readonly printState: MenuPrintState = this.actions.printState;
  /** @internal */
  protected readonly popups: Signal<DocxEditorPopups> = this.actions.popups;

  /** @internal */
  protected readonly exportInputs: Signal<Readonly<Record<string, unknown>>> = computed(() => {
    const state = this.exportState;
    return {
      open: true,
      format: state.format(),
      pending: state.pending(),
      error: state.error(),
      closeHandler: state.dismiss,
    };
  });

  /** @internal */
  protected readonly printInputs: Signal<Readonly<Record<string, unknown>>> = computed(() => {
    const state = this.printState;
    return {
      open: true,
      pending: state.pending(),
      error: state.error(),
      url: state.url(),
      closeHandler: state.close,
      choosing: state.choosing(),
      settings: state.settings(),
      settingsChangeHandler: state.changeSettings,
      printHandler: state.confirm,
    };
  });
}
