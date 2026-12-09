// The side panes of `<docx-editor>`: the navigation, text blocks, keywords, and review panes. They live in
// their own component so the packaged editor template stays under its line cap as panes are
// added. The host has the class `docx-side-panes`, which the core stylesheet sets to
// `display: contents`: the panes stay flex items of the scroll container, as before.

import {
  ChangeDetectionStrategy,
  Component,
  input,
  output,
  type InputSignal,
  type OutputEmitterRef,
} from '@angular/core';

import type { DocxEditorNavigationOptions } from './docx-editor.component';
import { DocxEditorKeywordsComponent } from './keywords/keywords-pane.component';
import type { DocxEditorKeywordsOptions } from './keywords/keywords-pane-options';
import { DocxEditorNavigationComponent } from './navigation/navigation.component';
import { DocxEditorReviewPaneComponent } from './review/review-pane.component';
import type { DocxTextBlockBoxStyle } from './text-blocks/text-block-box-style';
import type { DocxTextBlock, DocxTextBlockInsertEvent } from './text-blocks/text-block-insert';
import {
  DocxEditorTextBlocksComponent,
  type DocxEditorTextBlocksOptions,
} from './text-blocks/text-blocks.component';

/**
 * The resolved side panes of `<docx-editor>`. A `null` option leaves its pane out.
 *
 * @internal
 */
@Component({
  selector: 'docx-editor-side-panes',
  changeDetection: ChangeDetectionStrategy.OnPush,
  imports: [
    DocxEditorNavigationComponent,
    DocxEditorTextBlocksComponent,
    DocxEditorKeywordsComponent,
    DocxEditorReviewPaneComponent,
  ],
  host: { class: 'docx-side-panes' },
  template: `
    @if (navigation(); as pane) {
      <docx-editor-navigation
        [t]="pane.t"
        [toggle]="pane.toggle ?? true"
        [searchHighlight]="pane.searchHighlight ?? 'all'"
        [findShortcut]="pane.findShortcut ?? true"
        [goToShortcut]="pane.goToShortcut ?? true"
        [paneWidth]="pane.paneWidth"
        [defaultOpen]="pane.defaultOpen"
        [defaultTab]="pane.defaultTab"
        [open]="pane.open"
        [tab]="pane.tab"
        (openChange)="pane.onOpenChange?.($event)"
        (tabChange)="pane.onTabChange?.($event)"
      />
    }
    @if (textBlocks(); as blocksPane) {
      <docx-editor-text-blocks
        [blocks]="blocksPane.blocks"
        [title]="blocksPane.title"
        [t]="blocksPane.t"
        [toggle]="blocksPane.toggle ?? true"
        [searchable]="blocksPane.searchable ?? true"
        [side]="blocksPane.side ?? 'end'"
        [paneWidth]="blocksPane.paneWidth"
        [defaultOpen]="blocksPane.defaultOpen"
        [open]="blocksPane.open"
        [insertModeToggle]="blocksPane.insertModeToggle ?? true"
        [defaultInsertMode]="blocksPane.defaultInsertMode"
        [insertMode]="blocksPane.insertMode"
        [textBoxStyle]="textBoxStyle()"
        [textBoxStyleControls]="blocksPane.textBoxStyleControls ?? false"
        (textBoxStyleChange)="onTextBoxStyle(blocksPane, $event)"
        (openChange)="blocksPane.onOpenChange?.($event)"
        (insertModeChange)="blocksPane.onInsertModeChange?.($event)"
        [creatable]="blocksPane.creatable ?? false"
        [snap]="blocksPane.snap"
        (insert)="onTextBlockInsert(blocksPane, $event)"
        (blockCreate)="onTextBlockCreate(blocksPane, $event)"
      />
    }
    @if (keywords(); as keywordsPane) {
      <docx-editor-keywords
        [keys]="keywordsPane.keys"
        [values]="keywordsPane.values"
        [insertKeys]="keywordsPane.insertKeys"
        [open]="keywordsPane.open"
        [defaultOpen]="keywordsPane.defaultOpen"
        [side]="keywordsPane.side ?? 'end'"
        [paneWidth]="keywordsPane.paneWidth"
        [title]="keywordsPane.title"
        [t]="keywordsPane.t"
        [options]="keywordsPane.options"
        (openChange)="keywordsPane.onOpenChange?.($event)"
        (valuesChange)="keywordsPane.onValuesChange?.($event)"
        (replace)="keywordsPane.onReplace?.($event)"
        (restore)="keywordsPane.onRestore?.($event)"
      />
    }
    <!-- The review pane sits in the review gutter of the scroll container. The keywords pane is
         a flex item of the content box, so it opens beside the gutter, not over it. -->
    @if (reviewPane()) {
      <docx-editor-review-pane />
    }
  `,
})
export class DocxEditorSidePanesComponent {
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

  /** Emits each text box style that the user picks in the text blocks pane. */
  readonly textBoxStyleChange: OutputEmitterRef<DocxTextBlockBoxStyle> =
    output<DocxTextBlockBoxStyle>();
  /** Emits after a card of the text blocks pane inserts a block or is refused. */
  readonly textBlockInsert: OutputEmitterRef<DocxTextBlockInsertEvent> =
    output<DocxTextBlockInsertEvent>();
  /** Emits each block that the user creates in the text blocks pane. */
  readonly textBlockCreate: OutputEmitterRef<DocxTextBlock> = output<DocxTextBlock>();

  protected onTextBoxStyle(pane: DocxEditorTextBlocksOptions, style: DocxTextBlockBoxStyle): void {
    this.textBoxStyleChange.emit(style);
    pane.onTextBoxStyleChange?.(style);
  }

  protected onTextBlockInsert(
    pane: DocxEditorTextBlocksOptions,
    event: DocxTextBlockInsertEvent
  ): void {
    pane.onInsert?.(event);
    this.textBlockInsert.emit(event);
  }

  protected onTextBlockCreate(pane: DocxEditorTextBlocksOptions, block: DocxTextBlock): void {
    pane.onBlockCreate?.(block);
    this.textBlockCreate.emit(block);
  }
}
