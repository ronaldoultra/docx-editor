// The `angular-review-pane` claims for the packaged editor: `<docx-editor>` mounts the review
// pane with a review module, shows the comment chrome with it, keeps all of it hidden with
// `[reviewPane]="false"`, and opens the keywords pane and the review pane at once.

import { ChangeDetectionStrategy, Component, signal, viewChild } from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import {
  createReviewModule,
  type DocxEditorInstance,
  type EditorModule,
} from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { contextMenuSlots, rightClick, scrollerOf } from '../../testing/context-menu';
import { docx, paragraph } from '../../testing/docx';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import { DocxEditorComponent } from '../docx-editor.component';

@Component({
  selector: 'spec-review-pane-packaged-host',
  imports: [DocxEditorComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor
    [document]="bytes"
    author="Reviewer"
    [modules]="modules()"
    [reviewPane]="reviewPane()"
  />`,
})
class PackagedReviewHost {
  readonly bytes = docx(paragraph('hello world'));
  readonly modules = signal<readonly EditorModule[] | undefined>([createReviewModule()]);
  readonly reviewPane = signal(true);
  readonly packaged = viewChild.required(DocxEditorComponent);
  editor(): DocxEditorInstance {
    return engineOf(this.packaged().getEditor());
  }
}

interface Opened {
  readonly fixture: ComponentFixture<PackagedReviewHost>;
  readonly element: HTMLElement;
  readonly editor: DocxEditorInstance;
  readonly settle: () => Promise<void>;
}

async function open(setup: (host: PackagedReviewHost) => void = () => {}): Promise<Opened> {
  const fixture = TestBed.createComponent(PackagedReviewHost);
  setup(fixture.componentInstance);
  const element = fixture.nativeElement as HTMLElement;
  document.body.append(element);
  await settle(fixture);
  const editor = fixture.componentInstance.editor();
  return { fixture, element, editor, settle: () => settle(fixture) };
}

const paneOf = (element: HTMLElement): HTMLElement | null =>
  element.querySelector<HTMLElement>('docx-editor-review-pane');
const commentsToggle = (element: HTMLElement): HTMLElement | null =>
  element.querySelector<HTMLElement>('[data-testid="docx-toolbar"] [data-slot="review.comments"]');

/** Select `hello` and open the context menu on it. */
async function contextMenuOnHello(opened: Opened): Promise<void> {
  const paragraphId = opened.editor.surface!.session.paragraphIds()[0]!;
  opened.editor.surface!.setSelection({
    anchor: { paragraphId, offset: 0 },
    head: { paragraphId, offset: 5 },
  });
  await opened.settle();
  await rightClick(scrollerOf(opened.element));
  await opened.settle();
}

describe('<docx-editor> review pane', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => {
    document.body.replaceChildren();
    TestBed.resetTestingModule();
  });

  test('with a review module, it mounts the pane and shows the comment chrome', async () => {
    const opened = await open();
    expect(paneOf(opened.element)).not.toBeNull();
    expect(commentsToggle(opened.element)).not.toBeNull();
    await contextMenuOnHello(opened);
    expect(contextMenuSlots(opened.element)).toContain('review.addComment');
  });

  test('without a review module, it mounts no pane and shows no comment chrome', async () => {
    const opened = await open((host) => host.modules.set(undefined));
    expect(paneOf(opened.element)).toBeNull();
    expect(commentsToggle(opened.element)).toBeNull();
  });

  test('[reviewPane]="false" keeps the pane and all comment chrome hidden', async () => {
    const opened = await open((host) => host.reviewPane.set(false));
    expect(paneOf(opened.element)).toBeNull();
    expect(commentsToggle(opened.element)).toBeNull();
    expect(opened.element.querySelector('[data-slot="review.addComment"]')).toBeNull();
    await contextMenuOnHello(opened);
    expect(contextMenuSlots(opened.element)).not.toContain('review.addComment');
    const viewport = opened.element.querySelector('docx-editor-viewport')!;
    expect(viewport.hasAttribute('data-review-pane')).toBe(false);
  });

  test('the keywords pane and the review pane open at once', async () => {
    const opened = await open();
    expect(opened.editor.exec({ type: 'toggleKeywordsPane' }).ok).toBe(true);
    if (!opened.editor.isReviewPaneOpen()) opened.editor.exec({ type: 'toggleReviewPane' });
    await opened.settle();

    const keywords = opened.element.querySelector<HTMLElement>('docx-editor-keywords')!;
    const pane = paneOf(opened.element)!;
    expect(keywords.getAttribute('data-open')).toBe('true');
    expect(pane.hasAttribute('data-open')).toBe(true);
    const viewport = opened.element.querySelector('docx-editor-viewport')!;
    expect(viewport.getAttribute('data-review-pane')).toBe('open');
    // The keywords pane is a flex item of the content box, and the review pane sits in the
    // review gutter: neither holds the other.
    expect(pane.contains(keywords)).toBe(false);
    expect(keywords.contains(pane)).toBe(false);
    expect(pane.parentElement).toBe(keywords.parentElement);
  });
});
