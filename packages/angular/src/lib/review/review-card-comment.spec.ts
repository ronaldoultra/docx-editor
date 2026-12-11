// The `angular-review-pane` claims for the comment card actions: reply with undo, edit,
// resolve and reopen, delete a thread with its replies, no actions on a read-only card, and a
// refusal that keeps the user's text.

import { ChangeDetectionStrategy, Component, viewChild } from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import {
  createReviewModule,
  type DocxEditorInstance,
  type EditorModule,
} from '@docx-editor.dev/core/editor';
import { en } from '@docx-editor.dev/core/i18n';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { docx, paragraph } from '../../testing/docx';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorRootDirective } from '../root.directive';
import { DocxEditorViewportComponent } from '../viewport.component';
import { DocxEditorReviewPaneComponent } from './review-pane.component';

@Component({
  selector: 'spec-review-card-comment-host',
  imports: [
    DocxEditorRootDirective,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    DocxEditorReviewPaneComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes" author="Reviewer" [modules]="modules">
    <docx-editor-viewport>
      <docx-editor-content />
      <docx-editor-review-pane />
    </docx-editor-viewport>
  </ng-container>`,
})
class ReviewCardCommentHost {
  readonly bytes = docx(paragraph('hello world'));
  readonly modules: readonly EditorModule[] = [createReviewModule()];
  readonly root = viewChild.required(DocxEditorRootDirective);
  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

interface Opened {
  readonly fixture: ComponentFixture<ReviewCardCommentHost>;
  readonly pane: HTMLElement;
  readonly editor: DocxEditorInstance;
  readonly settle: () => Promise<void>;
}

/** Open the editor with one comment on `hello`, by `author`, and the pane open. */
async function open(author?: string): Promise<Opened> {
  const fixture = TestBed.createComponent(ReviewCardCommentHost);
  document.body.append(fixture.nativeElement as HTMLElement);
  await settle(fixture);
  const editor = fixture.componentInstance.editor();
  const paragraphId = editor.surface!.session.paragraphIds()[0]!;
  editor.surface!.setSelection({
    anchor: { paragraphId, offset: 0 },
    head: { paragraphId, offset: 5 },
  });
  const added = author ? editor.addComment('First note', author) : editor.addComment('First note');
  expect(added.ok).toBe(true);
  if (!editor.snapshot().reviewPaneOpen) editor.exec({ type: 'toggleReviewPane' });
  await settle(fixture);
  const pane = (fixture.nativeElement as HTMLElement).querySelector<HTMLElement>(
    'docx-editor-review-pane'
  )!;
  return { fixture, pane, editor, settle: () => settle(fixture) };
}

const comments = (editor: DocxEditorInstance) =>
  editor.getReviewItems().filter((item) => item.kind === 'comment');
const cardOf = (pane: HTMLElement): HTMLElement | null =>
  pane.querySelector<HTMLElement>('[data-testid="review-card"]');
const byTestId = <T extends HTMLElement = HTMLButtonElement>(root: HTMLElement, id: string) =>
  root.querySelector<T>(`[data-testid="${id}"]`);

async function click(opened: Opened, id: string): Promise<void> {
  byTestId(opened.pane, id)!.click();
  await opened.settle();
}

async function type(opened: Opened, text: string): Promise<void> {
  const field = byTestId<HTMLTextAreaElement>(opened.pane, 'review-composer-input')!;
  field.value = text;
  field.dispatchEvent(new Event('input', { bubbles: true }));
  await opened.settle();
}

describe('DocxReviewCardCommentComponent actions', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => {
    document.body.replaceChildren();
    TestBed.resetTestingModule();
  });

  test('a reply shows inside the card, and undo removes it', async () => {
    const opened = await open();
    await click(opened, 'review-reply');
    await type(opened, 'Agreed');
    await click(opened, 'review-composer-submit');

    const card = cardOf(opened.pane)!;
    const replies = card.querySelectorAll('.docx-review__reply');
    expect(replies).toHaveLength(1);
    expect(replies[0]!.querySelector('.docx-review__text')?.textContent).toBe('Agreed');
    expect(replies[0]!.querySelector('.docx-review__author')?.textContent?.trim()).toBe('Reviewer');
    // The composer closes, and the actions show again.
    expect(byTestId(opened.pane, 'review-composer-input')).toBeNull();
    expect(byTestId(opened.pane, 'review-reply')).not.toBeNull();

    opened.editor.exec({ type: 'undo' });
    await opened.settle();
    expect(cardOf(opened.pane)!.querySelectorAll('.docx-review__reply')).toHaveLength(0);
    expect(comments(opened.editor)).toHaveLength(1);
  });

  test('edit replaces the comment text, and Cancel keeps it', async () => {
    const opened = await open();
    await click(opened, 'review-edit');
    const field = byTestId<HTMLTextAreaElement>(opened.pane, 'review-composer-input')!;
    expect(field.value).toBe('First note');
    await type(opened, 'Changed');
    await click(opened, 'review-composer-cancel');
    expect(comments(opened.editor)[0]!.text).toBe('First note');

    await click(opened, 'review-edit');
    await type(opened, 'Second note');
    await click(opened, 'review-composer-submit');
    expect(comments(opened.editor)[0]!.text).toBe('Second note');
    const card = cardOf(opened.pane)!;
    expect(card.querySelector(':scope > .docx-review__text')?.textContent).toBe('Second note');
    expect(byTestId(opened.pane, 'review-composer-input')).toBeNull();
  });

  test('resolve and reopen show the card as resolved and then as open', async () => {
    const opened = await open();
    const resolve = () => byTestId(opened.pane, 'review-resolve')!;
    expect(resolve().textContent?.trim()).toBe(en.comments?.resolve);

    await click(opened, 'review-resolve');
    expect(comments(opened.editor)[0]!.resolved).toBe(true);
    expect(cardOf(opened.pane)!.hasAttribute('data-resolved')).toBe(true);
    expect(cardOf(opened.pane)!.querySelector('.docx-review__resolved-status')?.textContent).toBe(
      en.review?.resolved
    );
    expect(resolve().textContent?.trim()).toBe(en.comments?.reopen);

    await click(opened, 'review-resolve');
    expect(comments(opened.editor)[0]!.resolved).toBe(false);
    expect(cardOf(opened.pane)!.hasAttribute('data-resolved')).toBe(false);
    expect(resolve().textContent?.trim()).toBe(en.comments?.resolve);
  });

  test('delete asks first, then removes the thread, its replies, and its anchor', async () => {
    const opened = await open();
    const thread = comments(opened.editor)[0]!;
    expect(opened.editor.replyToReviewItem(thread.key, 'Agreed').ok).toBe(true);
    await opened.settle();
    expect(comments(opened.editor)).toHaveLength(2);

    await click(opened, 'review-delete-comment');
    const confirm = byTestId<HTMLElement>(opened.pane, 'review-delete-confirm')!;
    expect(confirm.textContent).toContain(en.comments?.deleteConfirm);
    await click(opened, 'review-delete-cancel');
    expect(comments(opened.editor)).toHaveLength(2);
    expect(byTestId(opened.pane, 'review-delete-confirm')).toBeNull();

    await click(opened, 'review-delete-comment');
    await click(opened, 'review-delete-confirm-button');
    expect(comments(opened.editor)).toHaveLength(0);
    expect(cardOf(opened.pane)).toBeNull();
    expect(opened.editor.surface!.session.bodyText()).toContain('hello world');
    // The range markers leave with the thread, so nothing on the page is commented.
    expect(opened.editor.getReviewItems()).toHaveLength(0);
  });

  test('a card in viewing mode has no actions', async () => {
    const opened = await open();
    expect(byTestId(opened.pane, 'review-reply')).not.toBeNull();
    opened.editor.exec({ type: 'setEditingMode', mode: 'viewing' });
    await opened.settle();
    const card = cardOf(opened.pane)!;
    expect(card.querySelector('.docx-review__card-actions')).toBeNull();
    expect(card.querySelector('button')).toBeNull();
  });

  test('a refused edit shows the localized reason and keeps the text', async () => {
    const opened = await open('Ada');
    await click(opened, 'review-edit');
    await type(opened, 'My change');
    await click(opened, 'review-composer-submit');

    const refusal = byTestId<HTMLElement>(opened.pane, 'review-composer-refusal');
    expect(refusal?.textContent?.trim()).toBe(en.comments?.editPermission);
    const field = byTestId<HTMLTextAreaElement>(opened.pane, 'review-composer-input')!;
    expect(field.value).toBe('My change');
    expect(comments(opened.editor)[0]!.text).toBe('First note');
  });
});
