// Ports the claims of `packages/vue/test/document-refresh-edit.test.ts`, and checks the Compare
// documents dialog that the root renders for the engine's sessions.

import { ChangeDetectionStrategy, Component, viewChild } from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import {
  createDocumentRefresh,
  type CompareDocumentsEngine,
  type DocxEditorInstance,
  type EditorModule,
} from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { docx, paragraph, paraIdDocx } from '../../testing/docx';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import { DocxEditorContentComponent } from '../content.component';
import { injectEditorCommand } from '../editor-command';
import type { DocxEditorPopups } from '../popups/popup-config';
import { DocxEditorRootDirective } from '../root.directive';
import { DocxEditorViewportComponent } from '../viewport.component';

/** Answers with the revised bytes as the result, the way a compare answers with the redline. */
let compareEngine: CompareDocumentsEngine;

function reviewModule(): EditorModule {
  return {
    id: 'review',
    review: {
      displayModes: ['all-markup', 'proposed', 'original'],
      collectReviewItems: () => [],
      revisionItemsOfParagraph: () => [],
      compareDocuments: (original, revised, options) => compareEngine(original, revised, options),
      createCompareDocumentsDialog: () => ({ open() {}, destroy() {} }),
    },
  };
}

@Component({
  selector: 'spec-refresh-probe',
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: '',
})
class RefreshProbe {
  readonly undo = injectEditorCommand('history.undo');
  readonly redo = injectEditorCommand('history.redo');
}

@Component({
  selector: 'spec-refresh-host',
  imports: [
    DocxEditorRootDirective,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    RefreshProbe,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes">
    <docx-editor-viewport><spec-refresh-probe /><docx-editor-content /></docx-editor-viewport>
  </ng-container>`,
})
class RefreshHost {
  readonly bytes = paraIdDocx([
    ['00000001', 'Purpose of this agreement.'],
    ['00000002', 'Closing paragraph.'],
  ]);
  readonly root = viewChild.required(DocxEditorRootDirective);
  readonly probe = viewChild.required(RefreshProbe);
  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

@Component({
  selector: 'spec-compare-host',
  imports: [DocxEditorRootDirective, DocxEditorViewportComponent, DocxEditorContentComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container
    docxEditorRoot
    [document]="bytes"
    [modules]="modules"
    [author]="'Reviewer'"
    [popups]="popups"
  >
    <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
  </ng-container>`,
})
class CompareHost {
  readonly bytes = docx(paragraph('Original text'));
  readonly modules = [reviewModule()];
  popups: DocxEditorPopups | undefined = undefined;
  readonly root = viewChild.required(DocxEditorRootDirective);
  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

let fixture: ComponentFixture<object> | undefined;

async function mount<T extends object>(type: new () => T, setup: (host: T) => void = () => {}) {
  const created = TestBed.createComponent(type);
  fixture = created as ComponentFixture<object>;
  setup(created.componentInstance);
  document.body.appendChild(created.nativeElement);
  await settle(created, 4);
  return created;
}

beforeEach(() => {
  configureZoneless();
  compareEngine = () => ({ ok: false, code: 'invalidRevised', message: 'not set' });
});
afterEach(() => {
  fixture?.destroy();
  fixture = undefined;
  document.body.replaceChildren();
  TestBed.resetTestingModule();
});

describe('document refresh', () => {
  test('one undo reverts an applied update and one redo restores it', async () => {
    const view = await mount(RefreshHost);
    const host = view.componentInstance;
    const editor = host.editor();
    const { undo, redo } = host.probe();
    const text = () => editor.surface!.session.bodyText();
    expect(undo.isEnabled()).toBe(false);

    const refresh = createDocumentRefresh(editor);
    const submission = await refresh.capture();
    const result = await refresh.applyUpdate({
      submission,
      sequence: 1,
      bytes: paraIdDocx([
        ['00000001', 'Goal of this agreement.'],
        ['00000002', 'Closing paragraph.'],
      ]),
      mode: 'edit',
    });
    await settle(view, 4);
    expect(result).toMatchObject({ ok: true, mode: 'edit' });
    expect(text()).toContain('Goal of this agreement.');
    expect(undo.isEnabled()).toBe(true);

    undo.execute();
    await settle(view, 4);
    expect(text()).toContain('Purpose of this agreement.');
    expect(undo.isEnabled()).toBe(false);
    expect(redo.isEnabled()).toBe(true);

    redo.execute();
    await settle(view, 4);
    expect(text()).toContain('Goal of this agreement.');
  });
});

describe('docx-editor-compare-documents-dialog', () => {
  const selector = '[data-docx-dialog="compareDocuments"]';

  async function openDialog(setup: (host: CompareHost) => void = () => {}) {
    const view = await mount(CompareHost, setup);
    const editor = view.componentInstance.editor();
    expect(editor.exec({ type: 'openCompareDocumentsDialog' }).ok).toBe(true);
    await settle(view, 2);
    return { view, editor, dialog: document.querySelector<HTMLElement>(selector) };
  }

  function part(dialog: HTMLElement, name: string): HTMLButtonElement {
    return dialog.querySelector<HTMLButtonElement>(`[data-docx-part="${name}"]`)!;
  }

  /** Choose `bytes` in the file input. jsdom cannot set `files`, so the spec defines it. */
  function chooseFile(dialog: HTMLElement, bytes: Uint8Array): void {
    const input = dialog.querySelector<HTMLInputElement>('[data-docx-field="revised"] input')!;
    const file = { name: 'revised.docx', arrayBuffer: async () => bytes.slice().buffer };
    Object.defineProperty(input, 'files', { configurable: true, value: [file] });
    input.dispatchEvent(new Event('change'));
  }

  test('the root renders the packaged dialog with the default author', async () => {
    const { dialog } = await openDialog();
    expect(dialog).not.toBeNull();
    expect(dialog!.classList.contains('docx-compare-documents-dialog')).toBe(true);
    expect(part(dialog!, 'title').textContent?.trim()).toBe('Compare documents');
    const author = dialog!.querySelector<HTMLInputElement>('[data-docx-field="authorName"] input')!;
    expect(author.value).toBe('Reviewer');
    expect(part(dialog!, 'apply').disabled).toBe(true);
  });

  test('Compare sends the draft, changes the document, and closes the dialog', async () => {
    const calls: Array<{ authorName?: string; detectFormatChanges?: boolean }> = [];
    const { view, editor, dialog } = await openDialog();
    const { readOoxmlPackage } = await import('@docx-editor.dev/core/store');
    compareEngine = (_original, revised, options) => {
      calls.push({ ...options });
      const read = readOoxmlPackage(revised);
      if (!read.ok) return { ok: false, code: 'invalidRevised', message: 'unreadable' };
      return { ok: true, package: read.package, revisionCount: 1, changed: true };
    };
    chooseFile(dialog!, docx(paragraph('Revised text')));
    const author = dialog!.querySelector<HTMLInputElement>('[data-docx-field="authorName"] input')!;
    author.value = 'Editor';
    author.dispatchEvent(new Event('input'));
    const formatting = dialog!.querySelector<HTMLInputElement>(
      '[data-docx-field="detectFormatChanges"] input'
    )!;
    formatting.click();
    await settle(view, 2);
    expect(part(dialog!, 'apply').disabled).toBe(false);
    part(dialog!, 'apply').click();
    await settle(view, 6);
    expect(calls).toEqual([expect.objectContaining({ authorName: 'Editor' })]);
    expect(calls[0]!.detectFormatChanges).toBe(false);
    expect(editor.surface!.session.bodyText()).toBe('Revised text');
    expect(document.querySelector(selector)).toBeNull();
  });

  test('a compare with no differences keeps the dialog open and says so', async () => {
    const { view, editor, dialog } = await openDialog();
    compareEngine = (original) => ({
      ok: true,
      package: original,
      revisionCount: 0,
      changed: false,
    });
    chooseFile(dialog!, docx(paragraph('Original text')));
    await settle(view, 2);
    part(dialog!, 'apply').click();
    await settle(view, 6);
    expect(document.querySelector(selector)).toBe(dialog);
    expect(part(dialog!, 'notice').textContent?.trim()).toBe('The documents have no differences.');
    expect(part(dialog!, 'cancel').textContent?.trim()).toBe('Close');
    expect(editor.surface!.session.bodyText()).toBe('Original text');
    part(dialog!, 'cancel').click();
    await settle(view, 2);
    expect(document.querySelector(selector)).toBeNull();
  });

  test('a refused compare shows the error and keeps the draft', async () => {
    const { view, dialog } = await openDialog();
    compareEngine = () => ({ ok: false, code: 'tooLarge', message: 'too large' });
    chooseFile(dialog!, docx(paragraph('Revised text')));
    await settle(view, 2);
    part(dialog!, 'apply').click();
    await settle(view, 6);
    expect(document.querySelector(selector)).toBe(dialog);
    expect(part(dialog!, 'error').textContent?.trim()).toBe(
      'The documents are too large to compare.'
    );
    expect(part(dialog!, 'apply').disabled).toBe(false);
  });

  test('Cancel ends the session and closes the dialog', async () => {
    const { view, dialog } = await openDialog();
    part(dialog!, 'cancel').click();
    await settle(view, 2);
    expect(document.querySelector(selector)).toBeNull();
  });

  test('a false popup entry cancels each session and renders nothing', async () => {
    const { dialog } = await openDialog((host) => (host.popups = { compareDocuments: false }));
    expect(dialog).toBeNull();
  });
});
