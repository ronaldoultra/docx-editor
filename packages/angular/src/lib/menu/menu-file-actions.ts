// The File > Export and File > Print state of one menu bar. The bar provides it, sets its
// sources, and runs its actions. The popups inside the bar read it.
import { DestroyRef, Injectable, Injector, inject, signal, untracked } from '@angular/core';
import type { ChromeExportHandlers } from '@docx-editor.dev/core/editor';
import { injectDocxEditor } from '../context';
import { injectTranslation } from '../i18n';
import { injectDocxEditorPopups } from '../popups/popup-config';
import { MenuExportState } from './menu-export';
import { MenuPrintState } from './menu-print';

/** The inputs of the bar that the actions read. @internal */
export interface MenuFileSources {
  readonly exporters: ChromeExportHandlers | undefined;
  readonly fileName: string | undefined;
  readonly printSettings: boolean | undefined;
  /** A node of the bar: the download link is clicked in its document. */
  readonly owner: Node | null;
}

const NO_SOURCES: MenuFileSources = {
  exporters: undefined,
  fileName: undefined,
  printSettings: undefined,
  owner: null,
};

/** @internal */
@Injectable()
export class DocxMenuFileActions {
  private readonly source = signal<() => MenuFileSources>(() => NO_SOURCES);
  private readonly sources = (): MenuFileSources => untracked(this.source)();

  /** The registry of the root. */
  readonly popups = injectDocxEditorPopups();

  /** File > Export. */
  readonly exportState: MenuExportState;
  /** File > Print. */
  readonly printState: MenuPrintState;

  constructor() {
    const editor = injectDocxEditor();
    const { t } = injectTranslation();
    this.exportState = new MenuExportState({
      editor,
      exporters: () => this.sources().exporters,
      fileName: () => this.sources().fileName,
      t,
      owner: () => this.sources().owner,
    });
    this.printState = new MenuPrintState({
      editor,
      exporters: () => this.sources().exporters,
      feedback: () => untracked(this.popups).print !== false,
      settingsStep: () =>
        this.sources().printSettings ?? untracked(this.popups).print === undefined,
      t,
      injector: inject(Injector),
    });
    inject(DestroyRef).onDestroy(() => this.printState.destroy());
  }

  /** Read the bar's inputs from `source`, which can read signals. */
  use(source: () => MenuFileSources): void {
    this.source.set(source);
  }
}
