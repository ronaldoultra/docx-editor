// Task 10.1d. Ports the claims of `packages/vue/test/use-comment-draft-request.test.ts`, and the
// Add comment claims of `context-menu.test.ts` with a registered review column. The claims
// without a column are in `context-menu/context-menu.spec.ts`.

import {
  ChangeDetectionStrategy,
  Component,
  DestroyRef,
  inject,
  signal,
  viewChild,
} from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import type { DocxEditorInstance, EditorModule } from '@docx-editor.dev/core/editor';
import { en } from '@docx-editor.dev/core/i18n';
import { afterEach, beforeEach, describe, expect, test, vi } from 'vitest';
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
import { injectEditorCommand } from '../editor-command';
import { DocxEditorRootDirective } from '../root.directive';
import { DocxEditorViewportComponent } from '../viewport.component';
import { injectCommentDraftRequest } from './comment-draft-request';
import { ReviewRailContext } from './review-rail';

const REVIEW_MODULE: EditorModule = {
  id: 'review',
  review: {
    displayModes: ['all-markup', 'proposed', 'original'],
    collectReviewItems: () => [],
    revisionItemsOfParagraph: () => [],
  },
};

let onDraft: () => void = () => {};

/** A host's own Add comment button over the slot. */
@Component({
  selector: 'spec-host-add-comment',
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<button
    type="button"
    data-testid="host-add-comment"
    [disabled]="!addComment.isEnabled()"
    [attr.title]="addComment.disabledReason() ?? ''"
    (click)="addComment.execute()"
  >
    Add comment
  </button>`,
})
class HostButton {
  readonly addComment = injectEditorCommand('review.addComment');
}

/** A host's own comment UI that serves the requests. */
@Component({ selector: 'spec-host-draft', template: '' })
class HostDraft {
  constructor() {
    injectCommentDraftRequest(() => onDraft());
  }
}

/** A review column that registers through the registry. */
@Component({ selector: 'spec-fake-rail', template: '' })
class FakeRail {
  constructor() {
    const rail = inject(ReviewRailContext)();
    const unregister = rail.register();
    const release = rail.registerCommentDraft(() => onDraft());
    inject(DestroyRef).onDestroy(() => {
      unregister();
      release();
    });
  }
}

@Component({
  selector: 'spec-comment-draft-host',
  imports: [
    DocxEditorRootDirective,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    DocxEditorContextMenuComponent,
    HostButton,
    HostDraft,
    FakeRail,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes" [modules]="modules">
    <spec-host-add-comment />
    @if (serving()) {
      @if (server === 'rail') {
        <spec-fake-rail />
      } @else {
        <spec-host-draft />
      }
    }
    <docx-editor-viewport>
      <docx-editor-content />
      <div docxEditorContextMenu></div>
    </docx-editor-viewport>
  </ng-container>`,
})
class CommentDraftHost {
  readonly bytes = docx(paragraph('hello world'));
  readonly modules = [REVIEW_MODULE];
  readonly serving = signal(false);
  server: 'host' | 'rail' = 'host';
  readonly root = viewChild.required(DocxEditorRootDirective);
  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

describe('injectCommentDraftRequest', () => {
  let fixture: ComponentFixture<CommentDraftHost> | undefined;

  beforeEach(() => configureZoneless());
  afterEach(() => {
    fixture?.destroy();
    fixture = undefined;
    onDraft = () => {};
    document.body.replaceChildren();
    TestBed.resetTestingModule();
  });

  async function mount(server: 'host' | 'rail') {
    fixture = TestBed.createComponent(CommentDraftHost);
    const host = fixture.componentInstance;
    host.server = server;
    document.body.appendChild(fixture.nativeElement);
    await settle(fixture, 4);
    const editor = host.editor();
    // jsdom lays nothing out, so the selection has no place on the page by itself.
    (editor as unknown as { getSelectionPlacement: () => unknown }).getSelectionPlacement = () => ({
      anchorY: 10,
    });
    const root: HTMLElement = fixture.nativeElement;
    const button = () => root.querySelector<HTMLButtonElement>('[data-testid="host-add-comment"]')!;
    return { host, editor, root, button };
  }

  async function serve(host: CommentDraftHost, on: boolean): Promise<void> {
    host.serving.set(on);
    await settle(fixture!, 4);
  }

  test('enables the button, serves the press, and a destroy disables it', async () => {
    const draft = vi.fn();
    onDraft = draft;
    const { host, button } = await mount('host');
    expect(button().disabled).toBe(true);
    expect(button().title).toBe(en.disabledReason.noCommentDraftView);
    await serve(host, true);
    expect(button().disabled).toBe(false);
    button().click();
    expect(draft).toHaveBeenCalledTimes(1);
    await serve(host, false);
    expect(button().disabled).toBe(true);
    expect(button().title).toBe(en.disabledReason.noCommentDraftView);
  });

  test('a review rail registered through the registry still serves the press', async () => {
    const draft = vi.fn();
    onDraft = draft;
    const { host, button } = await mount('rail');
    expect(button().disabled).toBe(true);
    await serve(host, true);
    expect(button().disabled).toBe(false);
    button().click();
    expect(draft).toHaveBeenCalledTimes(1);
    await serve(host, false);
    expect(button().disabled).toBe(true);
  });

  test('a host draft alone does not show the context menu row', async () => {
    const { host, root } = await mount('host');
    await serve(host, true);
    await rightClick(scrollerOf(root));
    expect(contextMenuPanel(root)).not.toBeNull();
    expect(root.querySelector('[data-slot="review.addComment"]')).toBeNull();
  });

  test('with a review rail, the Add comment row requests a draft and closes the menu', async () => {
    const draft = vi.fn();
    onDraft = draft;
    const { host, editor, root } = await mount('rail');
    await serve(host, true);
    const paragraphId = editor.surface!.session.paragraphIds()[0]!;
    editor.surface!.setSelection({
      anchor: { paragraphId, offset: 0 },
      head: { paragraphId, offset: 5 },
    });
    await settle(fixture!, 2);
    await rightClick(scrollerOf(root));
    const row = root.querySelector<HTMLButtonElement>('[data-slot="review.addComment"]');
    expect(row).not.toBeNull();
    expect(row!.getAttribute('aria-disabled')).toBeNull();
    expect(row!.textContent?.trim()).toBe(en.comments.addComment);
    // It follows the link row, at the end of the selection rows.
    expect(contextMenuSlots(root).slice(-2)).toEqual(['text.link', 'review.addComment']);
    row!.click();
    await settle(fixture!, 2);
    expect(draft).toHaveBeenCalledTimes(1);
    expect(contextMenuPanel(root)).toBeNull();
  });

  test('in viewing mode the row is disabled with the editing mode hint', async () => {
    const draft = vi.fn();
    onDraft = draft;
    const { host, editor, root } = await mount('rail');
    await serve(host, true);
    editor.exec({ type: 'setEditingMode', mode: 'viewing' });
    await settle(fixture!, 2);
    await rightClick(scrollerOf(root));
    const row = root.querySelector<HTMLButtonElement>('[data-slot="review.addComment"]');
    expect(row).not.toBeNull();
    expect(row!.getAttribute('aria-disabled')).toBe('true');
    expect(row!.title).toBe(en.editingMode.viewingHint);
    row!.click();
    expect(draft).not.toHaveBeenCalled();
  });
});
