// The `angular-review-pane` claims for the revision card actions and the active item sync:
// accept a tracked insertion, reject a tracked deletion, one undo step for each, a card click
// that activates the range, and a caret in a tracked insertion that activates its card.

import { ChangeDetectionStrategy, Component, signal, viewChild } from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import {
  createReviewModule,
  type DocxEditorInstance,
  type EditorModule,
} from '@docx-editor.dev/core/editor';
import { en } from '@docx-editor.dev/core/i18n';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { docx, paragraph, run } from '../../testing/docx';
import { configureZoneless, engineOf, settle, typeText } from '../../testing/harness';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorRootDirective } from '../root.directive';
import { DocxEditorViewportComponent } from '../viewport.component';
import { DocxEditorReviewPaneComponent } from './review-pane.component';

const DATE = '2026-01-02T03:04:05Z';
const inserted = (text: string): string =>
  `<w:ins w:id="10" w:author="Bob" w:date="${DATE}">${run(text)}</w:ins>`;
const deleted = (text: string): string =>
  `<w:del w:id="11" w:author="Bob" w:date="${DATE}">` +
  `<w:r><w:delText xml:space="preserve">${text}</w:delText></w:r></w:del>`;

@Component({
  selector: 'spec-review-card-revision-host',
  imports: [
    DocxEditorRootDirective,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    DocxEditorReviewPaneComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container
    docxEditorRoot
    [document]="bytes()"
    author="Reviewer"
    [modules]="modules"
  >
    <docx-editor-viewport>
      <docx-editor-content />
      <docx-editor-review-pane />
    </docx-editor-viewport>
  </ng-container>`,
})
class ReviewCardRevisionHost {
  readonly bytes = signal<Uint8Array>(docx(''));
  readonly modules: readonly EditorModule[] = [createReviewModule()];
  readonly root = viewChild.required(DocxEditorRootDirective);
  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

interface Opened {
  readonly fixture: ComponentFixture<ReviewCardRevisionHost>;
  readonly pane: HTMLElement;
  readonly editor: DocxEditorInstance;
  readonly settle: () => Promise<void>;
}

async function open(body: string): Promise<Opened> {
  const fixture = TestBed.createComponent(ReviewCardRevisionHost);
  fixture.componentInstance.bytes.set(docx(body));
  document.body.append(fixture.nativeElement as HTMLElement);
  await settle(fixture);
  const editor = fixture.componentInstance.editor();
  if (!editor.snapshot().reviewPaneOpen) editor.exec({ type: 'toggleReviewPane' });
  await settle(fixture);
  const pane = (fixture.nativeElement as HTMLElement).querySelector<HTMLElement>(
    'docx-editor-review-pane'
  )!;
  return { fixture, pane, editor, settle: () => settle(fixture) };
}

const cards = (pane: HTMLElement): HTMLElement[] =>
  Array.from(pane.querySelectorAll<HTMLElement>('[data-testid="review-card"]'));
const revisions = (editor: DocxEditorInstance) =>
  editor.getReviewItems().filter((item) => item.kind === 'revision');
const bodyText = (editor: DocxEditorInstance): string => editor.surface!.session.bodyText();

async function click(opened: Opened, card: HTMLElement, id: string): Promise<void> {
  card.querySelector<HTMLButtonElement>(`[data-testid="${id}"]`)!.click();
  await opened.settle();
}

async function undo(opened: Opened): Promise<void> {
  opened.editor.exec({ type: 'undo' });
  await opened.settle();
}

describe('DocxReviewCardRevisionComponent actions', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => {
    document.body.replaceChildren();
    TestBed.resetTestingModule();
  });

  test('accept keeps a suggested insertion as ordinary text, in one undo step', async () => {
    const opened = await open(paragraph('world'));
    opened.editor.exec({ type: 'setEditingMode', mode: 'suggesting' });
    typeText(opened.editor, 'hello ');
    opened.editor.exec({ type: 'setEditingMode', mode: 'editing' });
    await opened.settle();

    const [card] = cards(opened.pane) as [HTMLElement];
    expect(card.dataset['kind']).toBe('insert');
    expect(card.querySelector('[data-testid="review-accept"]')?.textContent?.trim()).toBe(
      en.review?.accept
    );
    await click(opened, card, 'review-accept');
    expect(revisions(opened.editor)).toHaveLength(0);
    expect(cards(opened.pane)).toHaveLength(0);
    expect(bodyText(opened.editor)).toContain('hello world');

    await undo(opened);
    expect(revisions(opened.editor)).toHaveLength(1);
    expect(cards(opened.pane)).toHaveLength(1);
  });

  test('reject brings a tracked deletion back as ordinary text, in one undo step', async () => {
    const opened = await open(`<w:p>${run('keep ')}${deleted('gone')}</w:p>`);
    const [card] = cards(opened.pane) as [HTMLElement];
    expect(card.dataset['kind']).toBe('delete');

    await click(opened, card, 'review-reject');
    expect(revisions(opened.editor)).toHaveLength(0);
    expect(cards(opened.pane)).toHaveLength(0);
    expect(bodyText(opened.editor)).toContain('keep gone');

    await undo(opened);
    expect(revisions(opened.editor)).toHaveLength(1);
    expect(cards(opened.pane)).toHaveLength(1);
  });

  test('a reply to a tracked change shows inside its card', async () => {
    const opened = await open(`<w:p>${run('Alpha ')}${inserted('one')}</w:p>`);
    const [card] = cards(opened.pane) as [HTMLElement];
    await click(opened, card, 'review-reply');
    const field = card.querySelector<HTMLTextAreaElement>('[data-testid="review-composer-input"]')!;
    field.value = 'Why?';
    field.dispatchEvent(new Event('input', { bubbles: true }));
    await opened.settle();
    await click(opened, card, 'review-composer-submit');

    const [shown] = cards(opened.pane) as [HTMLElement];
    const replies = shown.querySelectorAll('.docx-review__reply');
    expect(replies).toHaveLength(1);
    expect(replies[0]!.querySelector('.docx-review__text')?.textContent).toBe('Why?');
    expect(cards(opened.pane)).toHaveLength(1);
  });

  test('a card in viewing mode has no actions', async () => {
    const opened = await open(`<w:p>${run('Alpha ')}${inserted('one')}</w:p>`);
    opened.editor.exec({ type: 'setEditingMode', mode: 'viewing' });
    await opened.settle();
    const [card] = cards(opened.pane) as [HTMLElement];
    expect(card.querySelector('button')).toBeNull();
  });
});

describe('DocxEditorReviewPaneComponent active item sync', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => {
    document.body.replaceChildren();
    TestBed.resetTestingModule();
  });

  test('a click on a card activates its range and marks the card as active', async () => {
    const opened = await open(`<w:p>${run('Alpha ')}${inserted('one')}</w:p>`);
    const [card] = cards(opened.pane) as [HTMLElement];
    expect(card.hasAttribute('data-active')).toBe(false);

    card.querySelector<HTMLElement>('.docx-review__summary')!.click();
    await opened.settle();
    const [change] = revisions(opened.editor);
    expect(change?.isActive).toBe(true);
    expect(opened.editor.getActivatedReviewItemKey()).toBe(change?.key);
    expect(cards(opened.pane)[0]!.hasAttribute('data-active')).toBe(true);
  });

  test('a click on a card button does not activate the card', async () => {
    const opened = await open(`<w:p>${run('Alpha ')}${inserted('one')}</w:p>`);
    const [card] = cards(opened.pane) as [HTMLElement];
    await click(opened, card, 'review-reply');
    expect(revisions(opened.editor)[0]?.isActive).toBe(false);
  });

  test('a caret inside a tracked insertion marks its card as active', async () => {
    const opened = await open(`<w:p>${run('Alpha ')}${inserted('one')}</w:p>`);
    expect(cards(opened.pane)[0]!.hasAttribute('data-active')).toBe(false);

    const paragraphId = opened.editor.surface!.session.paragraphIds()[0]!;
    const caret = { paragraphId, offset: 7 };
    opened.editor.surface!.setSelection({ anchor: caret, head: caret });
    await opened.settle();
    expect(revisions(opened.editor)[0]?.isActive).toBe(true);
    expect(cards(opened.pane)[0]!.hasAttribute('data-active')).toBe(true);
  });
});
