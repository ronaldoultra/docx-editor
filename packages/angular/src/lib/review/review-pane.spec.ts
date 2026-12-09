// The `angular-review-pane` claims for the pane frame: the list of cards, the alignment with
// the anchors, the open state, and file text that renders as text. The pane is mounted inside a
// composed `docxEditorRoot`.

import { ChangeDetectionStrategy, Component, signal, viewChild } from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import {
  createReviewModule,
  runToolbarCommand,
  toolbarCommandState,
  type DocxEditorInstance,
  type EditorModule,
} from '@docx-editor.dev/core/editor';
import { en } from '@docx-editor.dev/core/i18n';
import { strToU8, zipSync } from 'fflate';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { docx, paragraph, run } from '../../testing/docx';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorRootDirective } from '../root.directive';
import { DocxEditorViewportComponent } from '../viewport.component';
import { REVIEW_CARD_ESTIMATED_HEIGHT } from './review-card-layout';
import { DocxEditorReviewPaneComponent } from './review-pane.component';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const DATE = '2026-01-02T03:04:05Z';

interface CommentSpec {
  readonly id: number;
  readonly text: string;
  readonly author?: string;
  readonly initials?: string;
}

const comment = ({ id, text, author = 'Ada', initials = 'AL' }: CommentSpec): string =>
  `<w:comment w:id="${id}" w:author="${author}" w:initials="${initials}" w:date="${DATE}">` +
  `${paragraph(text)}</w:comment>`;
const commented = (id: number, text: string): string =>
  `<w:commentRangeStart w:id="${id}"/>${run(text)}<w:commentRangeEnd w:id="${id}"/>` +
  `<w:r><w:commentReference w:id="${id}"/></w:r>`;
const inserted = (id: number, text: string): string =>
  `<w:ins w:id="${id}" w:author="Bob" w:date="${DATE}">${run(text)}</w:ins>`;

/** A document with a body and a comments part. */
function commentsDocx(body: string, comments: readonly CommentSpec[]): Uint8Array {
  return zipSync({
    '[Content_Types].xml': strToU8(
      `<Types xmlns="${CT}">` +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
        '<Override PartName="/word/comments.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml"/>' +
        '</Types>'
    ),
    '_rels/.rels': strToU8(
      `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`
    ),
    'word/_rels/document.xml.rels': strToU8(
      `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${R}/comments" Target="comments.xml"/></Relationships>`
    ),
    'word/document.xml': strToU8(
      `<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${body}</w:body></w:document>`
    ),
    'word/comments.xml': strToU8(
      `<w:comments xmlns:w="${W}">${comments.map(comment).join('')}</w:comments>`
    ),
  });
}

@Component({
  selector: 'spec-review-pane-host',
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
    [modules]="modules()"
  >
    <docx-editor-viewport>
      <docx-editor-content />
      <docx-editor-review-pane />
    </docx-editor-viewport>
  </ng-container>`,
})
class ReviewPaneHost {
  readonly bytes = signal<Uint8Array>(docx(''));
  readonly modules = signal<readonly EditorModule[]>([createReviewModule()]);
  readonly root = viewChild.required(DocxEditorRootDirective);
  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

interface Opened {
  readonly fixture: ComponentFixture<ReviewPaneHost>;
  readonly editor: DocxEditorInstance;
  readonly pane: HTMLElement;
  readonly settle: () => Promise<void>;
}

async function open(bytes: Uint8Array): Promise<Opened> {
  const fixture = TestBed.createComponent(ReviewPaneHost);
  fixture.componentInstance.bytes.set(bytes);
  document.body.append(fixture.nativeElement as HTMLElement);
  await settle(fixture);
  const editor = fixture.componentInstance.editor();
  if (!editor.snapshot().reviewPaneOpen) editor.exec({ type: 'toggleReviewPane' });
  await settle(fixture);
  const pane = (fixture.nativeElement as HTMLElement).querySelector<HTMLElement>(
    'docx-editor-review-pane'
  )!;
  return { fixture, editor, pane, settle: () => settle(fixture) };
}

const cards = (pane: HTMLElement): HTMLElement[] =>
  Array.from(pane.querySelectorAll<HTMLElement>('[data-testid="review-card"]'));

const slotTop = (card: HTMLElement): number =>
  Number.parseFloat(card.closest<HTMLElement>('.docx-review__slot')!.style.top);

describe('DocxEditorReviewPaneComponent', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => {
    document.body.replaceChildren();
    TestBed.resetTestingModule();
  });

  test('shows one card for a comment with a reply and one for a tracked insertion', async () => {
    const opened = await open(
      commentsDocx(`<w:p>${commented(1, 'Alpha ')}${inserted(10, 'one')}</w:p>`, [
        { id: 1, text: 'First note' },
      ])
    );
    const { editor, pane } = opened;
    const thread = editor.getReviewItems().find((item) => item.kind === 'comment')!;
    expect(editor.replyToReviewItem(thread.key, 'Agreed').ok).toBe(true);
    await opened.settle();

    const shown = cards(pane);
    expect(shown).toHaveLength(2);
    const [first, second] = shown as [HTMLElement, HTMLElement];
    expect(first.dataset['kind']).toBe('comment');
    expect(first.querySelector('.docx-review__author')?.textContent?.trim()).toBe('Ada');
    expect(first.querySelector('.docx-review__avatar')?.textContent?.trim()).toBe('AL');
    expect(first.querySelector('time')?.getAttribute('datetime')).toBe(DATE);
    expect(first.querySelector(':scope > .docx-review__text')?.textContent).toBe('First note');
    const replies = first.querySelectorAll('.docx-review__reply');
    expect(replies).toHaveLength(1);
    expect(replies[0]!.querySelector('.docx-review__text')?.textContent).toBe('Agreed');
    expect(replies[0]!.querySelector('.docx-review__author')?.textContent?.trim()).toBe('Reviewer');

    expect(second.dataset['kind']).toBe('insert');
    expect(second.querySelector('.docx-review__label')?.textContent).toBe(en.review?.inserted);
    expect(second.querySelector('.docx-review__author')?.textContent?.trim()).toBe('Bob');
    expect(second.querySelector('.docx-review__summary')?.textContent).toContain('one');
  });

  test('shows the localized empty state for a document without review content', async () => {
    const { pane } = await open(docx(paragraph('Plain text')));
    expect(cards(pane)).toHaveLength(0);
    const empty = pane.querySelector('[data-testid="review-empty"]');
    expect(empty?.textContent?.trim()).toBe(en.review?.empty);
  });

  test('registers a review column, so the viewport reserves the review gutter', async () => {
    const { fixture } = await open(docx(paragraph('Plain text')));
    const viewport = (fixture.nativeElement as HTMLElement).querySelector('docx-editor-viewport')!;
    expect(viewport.getAttribute('data-review-pane')).toBe('open');
  });

  test('two comments on one line show both cards, the second below the first', async () => {
    const { pane } = await open(
      commentsDocx(`<w:p>${commented(1, 'Alpha ')}${commented(2, 'Beta')}</w:p>`, [
        { id: 1, text: 'First note' },
        { id: 2, text: 'Second note' },
      ])
    );
    const shown = cards(pane);
    expect(shown.map((card) => card.querySelector('.docx-review__text')?.textContent)).toEqual([
      'First note',
      'Second note',
    ]);
    const [first, second] = shown.map(slotTop) as [number, number];
    // jsdom lays nothing out, so each card takes the estimated height.
    expect(second).toBeGreaterThanOrEqual(first + REVIEW_CARD_ESTIMATED_HEIGHT);
  });

  test('the Comments toggle hides the cards and shows as inactive', async () => {
    const opened = await open(
      commentsDocx(`<w:p>${commented(1, 'Alpha')}</w:p>`, [{ id: 1, text: 'Note' }])
    );
    const { editor, pane } = opened;
    expect(cards(pane)).toHaveLength(1);
    expect(toolbarCommandState(editor, 'review.comments').active).toBe(true);

    expect(runToolbarCommand(editor, 'review.comments').ok).toBe(true);
    await opened.settle();
    expect(cards(pane)).toHaveLength(0);
    expect(pane.hasAttribute('data-open')).toBe(false);
    expect(toolbarCommandState(editor, 'review.comments').active).toBe(false);

    expect(runToolbarCommand(editor, 'review.comments').ok).toBe(true);
    await opened.settle();
    expect(cards(pane)).toHaveLength(1);
  });

  test('renders markup in a comment and its author as text', async () => {
    const markup = '<img src=x onerror=alert(1)>';
    const escaped = '&lt;img src=x onerror=alert(1)&gt;';
    const { pane } = await open(
      commentsDocx(`<w:p>${commented(1, 'Alpha')}</w:p>`, [
        { id: 1, text: escaped, author: '&lt;b&gt;Eve&lt;/b&gt;', initials: '&lt;i&gt;' },
      ])
    );
    const [card] = cards(pane) as [HTMLElement];
    expect(card.querySelector('.docx-review__text')?.textContent).toBe(markup);
    expect(card.querySelector('.docx-review__author')?.textContent?.trim()).toBe('<b>Eve</b>');
    expect(card.querySelector('.docx-review__avatar')?.textContent?.trim()).toBe('<i>');
    expect(pane.querySelector('img, b, i')).toBeNull();
  });
});
