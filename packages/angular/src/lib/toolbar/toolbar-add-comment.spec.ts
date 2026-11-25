// Task 12.1: Toolbar Add comment (`<docx-toolbar-add-comment>`) claims from
// `toolbar-host-groups.test.ts`.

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
import { docx, paragraph } from '../../testing/docx';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import { measure, restoreResizeObserver, useMockResizeObserver } from '../../testing/toolbar';
import { DocxEditorContentComponent } from '../content.component';
import { ReviewRailContext } from '../review/review-rail';
import { DocxEditorRootDirective } from '../root.directive';
import { DocxEditorViewportComponent } from '../viewport.component';
import { DocxToolbarAddCommentComponent } from './toolbar-add-comment.component';
import { DocxToolbarGroupDirective } from './toolbar-group.directive';
import { DocxEditorToolbarComponent } from './toolbar.component';

const REVIEW_MODULE: EditorModule = {
  id: 'review',
  review: {
    displayModes: ['all-markup', 'proposed', 'original'],
    collectReviewItems: () => [],
    revisionItemsOfParagraph: () => [],
  },
};

let onDraft: () => void = () => {};

@Component({ selector: 'spec-toolbar-fake-rail', template: '' })
class FakeRailComponent {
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
  selector: 'spec-toolbar-add-comment-host',
  imports: [
    DocxEditorRootDirective,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    DocxEditorToolbarComponent,
    DocxToolbarAddCommentComponent,
    FakeRailComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes" [modules]="modules">
    <fieldset docxEditorToolbar [preset]="false">
      <docx-toolbar-add-comment [hidden]="hidden()" [className]="extraClass()" />
    </fieldset>
    @if (withRail()) {
      <spec-toolbar-fake-rail />
    }
    <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
  </ng-container>`,
})
class AddCommentHostComponent {
  readonly bytes = docx(paragraph('hello world'));
  readonly modules = [REVIEW_MODULE];
  readonly withRail = signal(true);
  readonly hidden = signal(false);
  readonly extraClass = signal<string | undefined>(undefined);
  readonly root = viewChild.required(DocxEditorRootDirective);
  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

@Component({
  selector: 'spec-toolbar-add-comment-overflow-host',
  imports: [
    DocxEditorRootDirective,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    DocxEditorToolbarComponent,
    DocxToolbarGroupDirective,
    DocxToolbarAddCommentComponent,
    FakeRailComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes" [modules]="modules">
    <fieldset docxEditorToolbar>
      <ng-template docxToolbarGroup="comments" label="Comments">
        <docx-toolbar-add-comment />
      </ng-template>
    </fieldset>
    <spec-toolbar-fake-rail />
    <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
  </ng-container>`,
})
class OverflowAddCommentHostComponent {
  readonly bytes = docx(paragraph('hello world'));
  readonly modules = [REVIEW_MODULE];
  readonly root = viewChild.required(DocxEditorRootDirective);
  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

describe('docx-toolbar-add-comment', () => {
  let fixture: ComponentFixture<object> | undefined;

  beforeEach(() => configureZoneless());
  afterEach(() => {
    fixture?.destroy();
    fixture = undefined;
    onDraft = () => {};
    restoreResizeObserver();
    document.body.replaceChildren();
    TestBed.resetTestingModule();
  });

  function stubPlacement(editor: DocxEditorInstance): void {
    (editor as unknown as { getSelectionPlacement: () => unknown }).getSelectionPlacement = () => ({
      anchorY: 10,
    });
  }

  test('requests a comment draft from the review rail and shows the viewing hint in viewing mode', async () => {
    const draft = vi.fn();
    onDraft = draft;
    const view = TestBed.createComponent(AddCommentHostComponent);
    fixture = view;
    document.body.append(view.nativeElement as HTMLElement);
    await settle(view, 4);

    const editor = view.componentInstance.editor();
    stubPlacement(editor);
    const paragraphId = editor.surface!.session.paragraphIds()[0]!;
    editor.surface!.setSelection({
      anchor: { paragraphId, offset: 0 },
      head: { paragraphId, offset: 5 },
    });
    await settle(view, 2);

    const button = (view.nativeElement as HTMLElement).querySelector<HTMLButtonElement>(
      '[data-slot="review.addComment"]'
    )!;
    expect(button).not.toBeNull();
    expect(button.disabled).toBe(false);
    expect(button.getAttribute('aria-label')).toBe(en.formattingBar.addComment);
    button.click();
    expect(draft).toHaveBeenCalledTimes(1);

    editor.exec({ type: 'setEditingMode', mode: 'viewing' });
    await settle(view, 2);
    expect(button.disabled).toBe(true);
    expect(button.title).toBe(en.editingMode.viewingHint);
  });

  test('renders nothing without a mounted review rail or when hidden', async () => {
    const view = TestBed.createComponent(AddCommentHostComponent);
    fixture = view;
    view.componentInstance.withRail.set(false);
    document.body.append(view.nativeElement as HTMLElement);
    await settle(view, 4);

    const root = view.nativeElement as HTMLElement;
    expect(root.querySelector('[data-slot="review.addComment"]')).toBeNull();

    view.componentInstance.withRail.set(true);
    view.componentInstance.hidden.set(true);
    await settle(view, 2);
    expect(root.querySelector('[data-slot="review.addComment"]')).toBeNull();
  });

  test('closes the More panel when pressed inside a collapsed host group', async () => {
    useMockResizeObserver();
    const draft = vi.fn();
    onDraft = draft;
    const view = TestBed.createComponent(OverflowAddCommentHostComponent);
    fixture = view;
    document.body.append(view.nativeElement as HTMLElement);
    await settle(view, 4);

    const editor = view.componentInstance.editor();
    stubPlacement(editor);
    const paragraphId = editor.surface!.session.paragraphIds()[0]!;
    editor.surface!.setSelection({
      anchor: { paragraphId, offset: 0 },
      head: { paragraphId, offset: 5 },
    });
    await settle(view, 2);

    const root = view.nativeElement as HTMLElement;
    const toolbar = root.querySelector<HTMLElement>('[data-testid="docx-toolbar"]')!;
    await measure(toolbar, 300, 90);
    await settle(view, 2);

    toolbar.querySelector<HTMLButtonElement>('[data-slot="toolbar.more"]')!.click();
    await settle(view, 2);
    const panel = root.querySelector<HTMLElement>('[data-testid="toolbar-overflow-panel"]')!;
    const button = panel.querySelector<HTMLButtonElement>('[data-slot="review.addComment"]')!;
    expect(button).not.toBeNull();
    expect(button.classList.contains('docx-toolbar__more-command')).toBe(true);
    button.click();
    await settle(view, 2);

    expect(draft).toHaveBeenCalledTimes(1);
    expect(root.querySelector('[data-testid="toolbar-overflow-panel"]')).toBeNull();
  });
});
