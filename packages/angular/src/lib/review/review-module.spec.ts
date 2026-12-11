// The `core-review-module` claims: `createReviewModule()` gives the editor a review queue in
// document order, records a suggesting-mode edit in that queue, unlocks the four display modes,
// and lets Accept all act on the queue.

import { ChangeDetectionStrategy, Component, signal, viewChild } from '@angular/core';
import { TestBed } from '@angular/core/testing';
import {
  createReviewModule,
  toolbarCommandState,
  type DocxEditorInstance,
  type EditorModule,
} from '@docx-editor.dev/core/editor';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { docx, paragraph, run } from '../../testing/docx';
import { configureZoneless, engineOf, settle, typeText } from '../../testing/harness';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorRootDirective, type DocxEditorRootMode } from '../root.directive';
import { DocxEditorViewportComponent } from '../viewport.component';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const DATE = '2026-01-02T03:04:05Z';

const comment = (id: number, text: string): string =>
  `<w:comment w:id="${id}" w:author="Ada" w:initials="AL" w:date="${DATE}">` +
  `${paragraph(text)}</w:comment>`;
const commented = (id: number, text: string): string =>
  `<w:commentRangeStart w:id="${id}"/>${run(text)}<w:commentRangeEnd w:id="${id}"/>` +
  `<w:r><w:commentReference w:id="${id}"/></w:r>`;
const inserted = (id: number, text: string): string =>
  `<w:ins w:id="${id}" w:author="Bob" w:date="${DATE}">${run(text)}</w:ins>`;
const deleted = (id: number, text: string): string =>
  `<w:del w:id="${id}" w:author="Bob" w:date="${DATE}">` +
  `<w:r><w:delText xml:space="preserve">${text}</w:delText></w:r></w:del>`;

/**
 * Two paragraphs with two comments and three tracked changes. In document order: comment
 * "First note", insertion "one", deletion "two", comment "Second note", insertion "three".
 */
function reviewDocx(): Uint8Array {
  const body =
    `<w:p>${commented(1, 'Alpha ')}${inserted(10, 'one')}</w:p>` +
    `<w:p>${deleted(11, 'two')}${commented(2, ' Beta')}${inserted(12, ' three')}</w:p>`;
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
      `<w:comments xmlns:w="${W}">${comment(1, 'First note')}${comment(2, 'Second note')}</w:comments>`
    ),
  });
}

@Component({
  selector: 'spec-review-module-host',
  imports: [DocxEditorRootDirective, DocxEditorViewportComponent, DocxEditorContentComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container
    docxEditorRoot
    [document]="bytes()"
    [mode]="mode()"
    [author]="author()"
    [modules]="modules()"
  >
    <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
  </ng-container>`,
})
class ReviewModuleHost {
  readonly bytes = signal<Uint8Array>(docx(''));
  readonly mode = signal<DocxEditorRootMode | undefined>(undefined);
  readonly author = signal<string | undefined>(undefined);
  readonly modules = signal<readonly EditorModule[]>([createReviewModule()]);
  readonly root = viewChild.required(DocxEditorRootDirective);
  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

async function open(
  bytes: Uint8Array,
  setup: (host: ReviewModuleHost) => void = () => {}
): Promise<{ editor: DocxEditorInstance; settle: () => Promise<void> }> {
  const fixture = TestBed.createComponent(ReviewModuleHost);
  fixture.componentInstance.bytes.set(bytes);
  setup(fixture.componentInstance);
  document.body.append(fixture.nativeElement as HTMLElement);
  await settle(fixture);
  return { editor: fixture.componentInstance.editor(), settle: () => settle(fixture) };
}

const queue = (editor: DocxEditorInstance): string[] =>
  editor.getReviewItems().map((item) => `${item.kind}:${item.text}`);

async function documentXml(editor: DocxEditorInstance): Promise<string> {
  const files = unzipSync(new Uint8Array(await editor.save()));
  return strFromU8(files['word/document.xml']!);
}

const DISPLAY_SLOTS = [
  'review.allMarkup',
  'review.simpleMarkup',
  'review.noMarkup',
  'review.original',
] as const;

describe('createReviewModule', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => {
    document.body.replaceChildren();
    TestBed.resetTestingModule();
  });

  test('lists two comments and three tracked changes in document order', async () => {
    const { editor } = await open(reviewDocx());
    expect(queue(editor)).toEqual([
      'comment:First note',
      'revision:one',
      'revision:two',
      'comment:Second note',
      'revision: three',
    ]);
    const first = editor.getReviewItems()[0]!;
    expect(first).toMatchObject({ author: 'Ada', initials: 'AL', date: DATE });
  });

  test('lists an insertion typed in suggesting mode', async () => {
    const { editor, settle: wait } = await open(docx(paragraph('Hello')), (host) => {
      host.mode.set('suggesting');
      host.author.set('Ada');
    });
    expect(editor.getReviewItems()).toEqual([]);
    typeText(editor, 'Hi ');
    await wait();
    const items = editor.getReviewItems();
    expect(items).toHaveLength(1);
    expect(items[0]).toMatchObject({ kind: 'revision', text: 'Hi ', author: 'Ada' });
  });

  test('enables the four display modes by default', async () => {
    const { editor } = await open(reviewDocx());
    for (const slot of DISPLAY_SLOTS) {
      expect(toolbarCommandState(editor, slot).enabled, slot).toBe(true);
    }
  });

  // The engine does not gate the display mode commands on this list yet, so the spec checks
  // the list that the module contributes.
  test('contributes only the default display modes that the options name', () => {
    expect(createReviewModule().review?.displayModes).toEqual([
      'all-markup',
      'simple-markup',
      'proposed',
      'original',
    ]);
    const narrowed = createReviewModule({ displayModes: ['proposed', 'all-markup'] });
    expect(narrowed.review?.displayModes).toEqual(['all-markup', 'proposed']);
  });

  test('Next change and Previous change step through the tracked changes', async () => {
    const { editor, settle: wait } = await open(reviewDocx());
    const active = (): string | undefined =>
      editor.getReviewItems().find((item) => item.kind === 'revision' && item.isActive)?.text;
    for (const expected of ['one', 'two', ' three', 'one']) {
      expect(editor.exec({ type: 'navigateReviewChange', direction: 'next' }).ok).toBe(true);
      await wait();
      expect(active()).toBe(expected);
    }
    expect(editor.exec({ type: 'navigateReviewChange', direction: 'previous' }).ok).toBe(true);
    await wait();
    expect(active()).toBe(' three');
  });

  test('Accept all leaves no tracked changes and keeps the comments', async () => {
    const { editor, settle: wait } = await open(reviewDocx());
    const result = editor.exec({ type: 'resolveAllReviewChanges', action: 'accept' });
    expect(result.ok).toBe(true);
    await wait();
    expect(queue(editor)).toEqual(['comment:First note', 'comment:Second note']);
    const xml = await documentXml(editor);
    expect(xml).not.toMatch(/<w:(ins|del)\b/);
    expect(editor.getParagraphs().map((p) => p.acceptedText)).toEqual(['Alpha one', ' Beta three']);
  });
});
