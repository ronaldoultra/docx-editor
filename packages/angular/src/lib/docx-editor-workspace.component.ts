// The workspace of `<docx-editor>`: the viewport with the side panes, the header, footer, and
// note chrome, the pages, the vertical ruler, and the context menu, plus the page number and the
// loading overlay, and the host panes before and after the pages. It lives in its own component so the packaged editor template stays under its
// line cap. The component is the workspace element itself (`div[docxEditorWorkspace]`), so the
// DOM does not get a new wrapper element.

import { NgTemplateOutlet } from '@angular/common';
import {
  ChangeDetectionStrategy,
  Component,
  Injector,
  booleanAttribute,
  inject,
  input,
  output,
  type InputSignal,
  type InputSignalWithTransform,
  type OutputEmitterRef,
  type Signal,
  type TemplateRef,
} from '@angular/core';

import { DocxEditorContentComponent } from './content.component';
import { DocxEditorContextMenuComponent } from './context-menu/context-menu.component';
import type {
  DocxEditorContextMenuOptions,
  DocxEditorNavigationOptions,
} from './docx-editor.component';
import { DocxEditorSidePanesComponent } from './docx-editor-side-panes.component';
import { DocxEditorHeaderFooterChromeComponent } from './header-footer/header-footer-chrome.component';
import { injectChromeDir, type DocxEditorDirection } from './i18n';
import type { DocxEditorKeywordsOptions } from './keywords/keywords-pane-options';
import { DocxEditorLoadingComponent } from './loading/loading.component';
import { DocxEditorNotesChromeComponent } from './notes/notes-chrome.component';
import { DocxEditorPageNumberComponent } from './page-number/page-number.component';
import { DocxEditorVerticalRulerComponent } from './ruler/rulers.component';
import type { DocxTextBlockBoxStyle } from './text-blocks/text-block-box-style';
import type { DocxTextBlock, DocxTextBlockInsertEvent } from './text-blocks/text-block-insert';
import type { DocxEditorTextBlocksOptions } from './text-blocks/text-blocks.component';
import { DocxEditorViewportComponent } from './viewport.component';

/**
 * The resolved workspace of `<docx-editor>`. A `null` option leaves its part out.
 *
 * @internal
 */
@Component({
  selector: 'div[docxEditorWorkspace]',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [
    NgTemplateOutlet,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    DocxEditorContextMenuComponent,
    DocxEditorSidePanesComponent,
    DocxEditorHeaderFooterChromeComponent,
    DocxEditorNotesChromeComponent,
    DocxEditorPageNumberComponent,
    DocxEditorLoadingComponent,
    DocxEditorVerticalRulerComponent,
  ],
  host: { 'data-testid': 'docx-editor-workspace', class: 'docx-ng-workspace' },
  template: `
    <!-- The host panes render with this injector, which is below the root, so a pane reads the
         editor. The workspace is a flex row in the chrome direction. -->
    @if (chrome() && start(); as pane) {
      <ng-container [ngTemplateOutlet]="pane" [ngTemplateOutletInjector]="injector" />
    }
    <docx-editor-viewport class="docx-ng-viewport">
      <docx-editor-side-panes
        [navigation]="chrome() ? navigation() : null"
        [textBlocks]="textBlocks()"
        [keywords]="keywords()"
        [reviewPane]="reviewPane()"
        [textBoxStyle]="textBoxStyle()"
        (textBoxStyleChange)="textBoxStyleChange.emit($event)"
        (textBlockInsert)="textBlockInsert.emit($event)"
        (textBlockCreate)="textBlockCreate.emit($event)"
      />
      @if (chrome()) {
        <docx-editor-header-footer-chrome />
        <docx-editor-notes-chrome />
      }
      <docx-editor-content />
      @if (chrome() && showRulers()) {
        <!-- The inline start of the chrome direction: the right edge in a right-to-left
             interface. -->
        <div class="docx-ng-vertical-ruler" [attr.dir]="chromeDir() ?? null">
          <docx-editor-vertical-ruler />
        </div>
      }
      @if (contextMenu(); as panel) {
        <div
          docxEditorContextMenu
          [preset]="panel.preset ?? true"
          [disabled]="panel.disabled ?? false"
          [t]="panel.t"
          [className]="panel.className"
          [splitCellHandler]="panel.splitCellHandler"
          (openChange)="panel.onOpenChange?.($event)"
        ></div>
      }
    </docx-editor-viewport>
    @if (chrome() && end(); as pane) {
      <ng-container [ngTemplateOutlet]="pane" [ngTemplateOutletInjector]="injector" />
    }
    <docx-editor-page-number />
    @if (chrome()) {
      <docx-editor-loading overlay [when]="loading()" [indicator]="loadingIndicator()" />
    }
  `,
})
export class DocxEditorWorkspaceComponent {
  /** Show the chrome: the navigation pane, the header, footer, and note chrome, and the overlay. */
  readonly chrome: InputSignalWithTransform<boolean, unknown> = input(true, {
    transform: booleanAttribute,
  });
  /** Show the vertical ruler. It shows only with `chrome`. */
  readonly showRulers: InputSignal<boolean> = input(false);
  /** The navigation pane options, or `null` for no pane. */
  readonly navigation: InputSignal<DocxEditorNavigationOptions | null> =
    input<DocxEditorNavigationOptions | null>(null);
  /** The text blocks pane options, or `null` for no pane. */
  readonly textBlocks: InputSignal<DocxEditorTextBlocksOptions | null> =
    input<DocxEditorTextBlocksOptions | null>(null);
  /** The keywords pane options, or `null` for no pane. */
  readonly keywords: InputSignal<DocxEditorKeywordsOptions | null> =
    input<DocxEditorKeywordsOptions | null>(null);
  /** Mount the review pane. */
  readonly reviewPane: InputSignal<boolean> = input(false);
  /** The pane default style of new text boxes. */
  readonly textBoxStyle: InputSignal<DocxTextBlockBoxStyle | undefined> = input<
    DocxTextBlockBoxStyle | undefined
  >(undefined);
  /** The packaged context menu options, or `null` for no packaged menu. */
  readonly contextMenu: InputSignal<DocxEditorContextMenuOptions | null> =
    input<DocxEditorContextMenuOptions | null>(null);
  /** Show the loading overlay while this is `true`, on top of the engine's own loading state. */
  readonly loading: InputSignal<boolean> = input(false);
  /** A host indicator template in place of the packaged spinner. */
  readonly loadingIndicator: InputSignal<TemplateRef<unknown> | undefined> = input<
    TemplateRef<unknown> | undefined
  >(undefined);

  /** The host template of the pane before the pages. It shows only with `chrome`. */
  readonly start: InputSignal<TemplateRef<unknown> | undefined> = input<
    TemplateRef<unknown> | undefined
  >(undefined);
  /** The host template of the pane after the pages. It shows only with `chrome`. */
  readonly end: InputSignal<TemplateRef<unknown> | undefined> = input<
    TemplateRef<unknown> | undefined
  >(undefined);

  /** Emits each text box style that the user picks in the text blocks pane. */
  readonly textBoxStyleChange: OutputEmitterRef<DocxTextBlockBoxStyle> =
    output<DocxTextBlockBoxStyle>();
  /** Emits after a card of the text blocks pane inserts a block or is refused. */
  readonly textBlockInsert: OutputEmitterRef<DocxTextBlockInsertEvent> =
    output<DocxTextBlockInsertEvent>();
  /** Emits each block that the user creates in the text blocks pane. */
  readonly textBlockCreate: OutputEmitterRef<DocxTextBlock> = output<DocxTextBlock>();

  /** @internal */
  protected readonly injector: Injector = inject(Injector);
  /** @internal */
  protected readonly chromeDir: Signal<DocxEditorDirection | undefined> = injectChromeDir();
}
