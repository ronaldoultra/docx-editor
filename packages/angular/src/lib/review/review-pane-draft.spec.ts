// The `angular-review-pane` claims for the comment draft: Add comment opens a draft card at the
// selection, Save adds the comment with the configured author, Cancel and Escape change nothing,
// a refused save keeps the text, and the Add comment controls show once a pane mounts.

import { ChangeDetectionStrategy, Component, signal, viewChild } from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import {
  createReviewModule,
  runToolbarCommand,
  type DocxEditorInstance,
  type EditorModule,
} from '@docx-editor.dev/core/editor';
import { en } from '@docx-editor.dev/core/i18n';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import {
  contextMenuPanel,
  contextMenuSlots,
  rightClick,
  scrollerOf,
} from '../../testing/context-menu';
import { docx, paragraph } from '../../testing/docx';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorContextMenuComponent } from '../context-menu/context-menu.component';
import { DocxEditorRootDirective } from '../root.directive';
import { DocxToolbarAddCommentComponent } from '../toolbar/toolbar-add-comment.component';
import { DocxEditorToolbarComponent } from '../toolbar/toolbar.component';
import { DocxEditorViewportComponent } from '../viewport.component';
import { DocxEditorReviewPaneComponent } from './review-pane.component';

@Component({
  selector: 'spec-review-draft-host',
  imports: [
    DocxEditorRootDirective,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    DocxEditorToolbarComponent,
    DocxToolbarAddCommentComponent,
    DocxEditorContextMenuComponent,
    DocxEditorReviewPaneComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes" author="Reviewer" [modules]="modules">
    <fieldset docxEditorToolbar [preset]="false">
      <docx-toolbar-add-comment />
    </fieldset>
    <docx-editor-viewport>
      <docx-editor-content />
      <div docxEditorContextMenu></div>
      @if (pane()) {
        <docx-editor-review-pane />
      }
    </docx-editor-viewport>
  </ng-container>`,
})
class ReviewDraftHost {
  readonly bytes = docx(paragraph('hello world'));
  readonly modules: readonly EditorModule[] = [createReviewModule()];
  readonly pane = signal(true);
  readonly root = viewChild.required(DocxEditorRootDirective);
  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

interface Opened {
  readonly fixture: ComponentFixture<ReviewDraftHost>;
  readonly element: HTMLElement;
  readonly editor: DocxEditorInstance;
  readonly settle: () => Promise<void>;
}

async function open(pane = true): Promise<Opened> {
  const fixture = TestBed.createComponent(ReviewDraftHost);
  fixture.componentInstance.pane.set(pane);
  const element = fixture.nativeElement as HTMLElement;
  document.body.append(element);
  await settle(fixture);
  const editor = fixture.componentInstance.editor();
  return { fixture, element, editor, settle: () => settle(fixture) };
}

/** Select the first five characters, `hello`. */
function selectHello(editor: DocxEditorInstance): void {
  const paragraphId = editor.surface!.session.paragraphIds()[0]!;
  editor.surface!.setSelection({
    anchor: { paragraphId, offset: 0 },
    head: { paragraphId, offset: 5 },
  });
}

const draftOf = (element: HTMLElement): HTMLElement | null =>
  element.querySelector<HTMLElement>('[data-testid="review-draft"]');
const fieldOf = (element: HTMLElement): HTMLTextAreaElement =>
  element.querySelector<HTMLTextAreaElement>('[data-testid="review-composer-input"]')!;
const buttonOf = (element: HTMLElement, id: 'submit' | 'cancel'): HTMLButtonElement =>
  element.querySelector<HTMLButtonElement>(`[data-testid="review-composer-${id}"]`)!;
const toolbarAddComment = (element: HTMLElement): HTMLButtonElement | null =>
  element.querySelector<HTMLButtonElement>(
    '[data-testid="docx-toolbar"] [data-slot="review.addComment"]'
  );

async function type(opened: Opened, text: string): Promise<void> {
  const field = fieldOf(opened.element);
  field.value = text;
  field.dispatchEvent(new Event('input', { bubbles: true }));
  await opened.settle();
}

/** Open a draft on `hello` from the toolbar. */
async function openDraft(opened: Opened): Promise<void> {
  selectHello(opened.editor);
  await opened.settle();
  toolbarAddComment(opened.element)!.click();
  await opened.settle();
}

const comments = (editor: DocxEditorInstance) =>
  editor.getReviewItems().filter((item) => item.kind === 'comment');

describe('review pane comment draft', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => {
    document.body.replaceChildren();
    TestBed.resetTestingModule();
  });

  test('Add comment opens a draft, and Save adds the comment with the configured author', async () => {
    const opened = await open();
    await openDraft(opened);
    expect(draftOf(opened.element)).not.toBeNull();
    expect(opened.editor.isReviewPaneOpen()).toBe(true);
    expect(fieldOf(opened.element).getAttribute('aria-label')).toBe(en.formattingBar.addComment);
    expect(buttonOf(opened.element, 'submit').disabled).toBe(true);

    await type(opened, 'Check this');
    expect(buttonOf(opened.element, 'submit').disabled).toBe(false);
    buttonOf(opened.element, 'submit').click();
    await opened.settle();

    const [added] = comments(opened.editor);
    expect(added).toMatchObject({ text: 'Check this', author: 'Reviewer' });
    expect(draftOf(opened.element)).toBeNull();
    const card = opened.element.querySelector('[data-testid="review-card"]')!;
    expect(card.querySelector('.docx-review__text')?.textContent).toBe('Check this');
    expect(card.querySelector('.docx-review__author')?.textContent?.trim()).toBe('Reviewer');
  });

  test('Cancel closes the draft and leaves the document unchanged', async () => {
    const opened = await open();
    await openDraft(opened);
    await type(opened, 'Never saved');
    buttonOf(opened.element, 'cancel').click();
    await opened.settle();
    expect(draftOf(opened.element)).toBeNull();
    expect(comments(opened.editor)).toEqual([]);
  });

  test('Escape in the draft closes it and leaves the document unchanged', async () => {
    const opened = await open();
    await openDraft(opened);
    await type(opened, 'Never saved');
    fieldOf(opened.element).dispatchEvent(
      new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true })
    );
    await opened.settle();
    expect(draftOf(opened.element)).toBeNull();
    expect(comments(opened.editor)).toEqual([]);
  });

  test('a refused save keeps the draft text and shows the localized reason', async () => {
    const opened = await open();
    await openDraft(opened);
    await type(opened, 'Check this');
    expect(opened.editor.setEditingMode('viewing').ok).toBe(true);
    await opened.settle();
    buttonOf(opened.element, 'submit').click();
    await opened.settle();

    expect(comments(opened.editor)).toEqual([]);
    expect(draftOf(opened.element)).not.toBeNull();
    expect(fieldOf(opened.element).value).toBe('Check this');
    const refusal = opened.element.querySelector('[data-testid="review-composer-refusal"]');
    expect(refusal?.textContent?.trim()).toBe(en.disabledReason.viewing);
  });

  test('in viewing mode the context menu Add comment row is disabled with the mode reason', async () => {
    const opened = await open();
    expect(opened.editor.setEditingMode('viewing').ok).toBe(true);
    selectHello(opened.editor);
    await opened.settle();
    await rightClick(scrollerOf(opened.element));
    await opened.settle();
    const row = contextMenuPanel(opened.element)!.querySelector<HTMLElement>(
      '[data-slot="review.addComment"]'
    )!;
    expect(row.getAttribute('aria-disabled')).toBe('true');
    expect(row.getAttribute('title')).toBe(en.editingMode.viewingHint);
    expect(runToolbarCommand(opened.editor, 'review.addComment').ok).toBe(false);
  });

  test('the toolbar and context menu Add comment rows show once the pane mounts', async () => {
    const opened = await open(false);
    selectHello(opened.editor);
    await opened.settle();
    expect(toolbarAddComment(opened.element)).toBeNull();
    await rightClick(scrollerOf(opened.element));
    expect(contextMenuSlots(opened.element)).not.toContain('review.addComment');
    document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }));

    opened.fixture.componentInstance.pane.set(true);
    await opened.settle();
    selectHello(opened.editor);
    await opened.settle();
    const button = toolbarAddComment(opened.element);
    expect(button).not.toBeNull();
    expect(button!.disabled).toBe(false);
    await rightClick(scrollerOf(opened.element));
    expect(contextMenuSlots(opened.element)).toContain('review.addComment');
  });
});
