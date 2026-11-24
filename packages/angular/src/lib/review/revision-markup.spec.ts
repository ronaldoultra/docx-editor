// Ports the claims of `packages/vue/test/revision-markup.test.ts`, and checks the Track changes
// options dialog that the root renders for the engine's sessions.

import { ChangeDetectionStrategy, Component, signal, viewChild } from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import type {
  DocxEditorInstance,
  EditorModule,
  ResolvedRevisionMarkup,
  RevisionMarkupOptions,
} from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test, vi } from 'vitest';
import { docx, paragraph } from '../../testing/docx';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorRootDirective } from '../root.directive';
import { DocxEditorViewportComponent } from '../viewport.component';
import { DocxEditorRevisionMarkupDirective } from './revision-markup.directive';

const native = vi.fn();
const REVIEW_MODULE: EditorModule = {
  id: 'review',
  review: {
    displayModes: ['all-markup', 'proposed', 'original'],
    collectReviewItems: () => [],
    revisionItemsOfParagraph: () => [],
    createRevisionMarkupDialog: () => ({ open: native, destroy: () => {} }),
  },
};

@Component({
  selector: 'spec-markup-controlled-host',
  imports: [DocxEditorRootDirective, DocxEditorViewportComponent, DocxEditorContentComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container
    docxEditorRoot
    [document]="bytes"
    [modules]="modules"
    [revisionMarkup]="settings()"
    (revisionMarkupChange)="onChange($event)"
  >
    <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
  </ng-container>`,
})
class ControlledHost {
  readonly bytes = docx(paragraph('Markup'));
  readonly modules = [REVIEW_MODULE];
  readonly settings = signal<RevisionMarkupOptions | undefined>(undefined);
  readonly changes: ResolvedRevisionMarkup[] = [];
  /** Write each change back to `settings`, as a controlled host does. */
  echo = false;
  readonly root = viewChild.required(DocxEditorRootDirective);
  onChange(value: ResolvedRevisionMarkup): void {
    this.changes.push(value);
    if (this.echo) this.settings.set(value);
  }
  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

@Component({
  selector: 'spec-markup-declaration-host',
  imports: [
    DocxEditorRootDirective,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    DocxEditorRevisionMarkupDirective,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes">
    <docx-editor-revision-markup
      [movedTo]="{ mark: 'bold' }"
      (revisionMarkupChange)="changes.push($event)"
    />
    <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
  </ng-container>`,
})
class DeclarationHost {
  readonly bytes = docx(paragraph('Markup'));
  readonly changes: ResolvedRevisionMarkup[] = [];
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

beforeEach(() => configureZoneless());
afterEach(() => {
  fixture?.destroy();
  fixture = undefined;
  native.mockClear();
  document.body.replaceChildren();
  TestBed.resetTestingModule();
});

describe('revision markup on the root', () => {
  test('the input and the engine update the same instance, and the output emits once', async () => {
    const view = await mount(ControlledHost, (host) =>
      host.settings.set({ insertions: { mark: 'bold' } })
    );
    const host = view.componentInstance;
    const instance = host.editor();
    expect(instance.snapshot().revisionMarkup.insertions.mark).toBe('bold');

    instance.setRevisionMarkup({ deletions: { color: 'blue' } });
    expect(host.changes.at(-1)?.deletions.color).toBe('blue');
    await settle(view, 2);
    // The root controls the settings, so its input applies again.
    expect(instance.snapshot().revisionMarkup.deletions.color).toBe('byAuthor');
    expect(host.changes).toHaveLength(1);

    host.settings.set({ insertions: { mark: 'italic' } });
    await settle(view, 2);
    expect(host.editor()).toBe(instance);
    expect(instance.snapshot().revisionMarkup.insertions.mark).toBe('italic');
    expect(host.changes).toHaveLength(1);
  });

  test('a controlled host that writes the change back gets one output', async () => {
    const view = await mount(ControlledHost, (host) => {
      host.settings.set({});
      host.echo = true;
    });
    const host = view.componentInstance;
    host.editor().setRevisionMarkup({ insertions: { mark: 'bold' } });
    await settle(view, 2);
    expect(host.editor().snapshot().revisionMarkup.insertions.mark).toBe('bold');
    expect(host.changes).toHaveLength(1);
  });

  test('without the input, the engine keeps its own settings', async () => {
    const view = await mount(ControlledHost);
    const host = view.componentInstance;
    host.editor().setRevisionMarkup({ deletions: { color: 'blue' } });
    await settle(view, 2);
    expect(host.editor().snapshot().revisionMarkup.deletions.color).toBe('blue');
    expect(host.changes).toHaveLength(1);
  });
});

describe('docx-editor-revision-markup', () => {
  test('a declaration leaves the other settings uncontrolled', async () => {
    const view = await mount(DeclarationHost);
    const host = view.componentInstance;
    const editor = host.editor();
    expect(editor.snapshot().revisionMarkup.movedTo.mark).toBe('bold');
    editor.setRevisionMarkup({ deletions: { color: 'blue' } });
    await settle(view, 2);
    expect(editor.snapshot().revisionMarkup.deletions.color).toBe('blue');
    expect(editor.snapshot().revisionMarkup.movedTo.mark).toBe('bold');
    expect(host.changes.at(-1)).toBe(editor.snapshot().revisionMarkup);
  });

  test('a declaration outside a root applies nothing and does not throw', async () => {
    @Component({
      selector: 'spec-markup-orphan-host',
      imports: [DocxEditorRevisionMarkupDirective],
      template: `<docx-editor-revision-markup [trackMoves]="false" />`,
    })
    class OrphanHost {}
    const view = await mount(OrphanHost);
    expect(view.nativeElement.querySelector('docx-editor-revision-markup')).not.toBeNull();
  });
});

describe('docx-editor-revision-markup-dialog', () => {
  async function openDialog() {
    const view = await mount(ControlledHost);
    const editor = view.componentInstance.editor();
    expect(editor.exec({ type: 'openRevisionMarkupDialog' }).ok).toBe(true);
    await settle(view, 3);
    const dialog = document.querySelector<HTMLElement>('[data-docx-dialog="revisionMarkup"]');
    expect(dialog).not.toBeNull();
    return { view, editor, dialog: dialog! };
  }

  function field(dialog: HTMLElement, name: string): HTMLElement {
    const element = dialog.querySelector<HTMLElement>(`[data-docx-field="${name}"]`);
    expect(element).not.toBeNull();
    return element!;
  }

  test('the root renders the packaged dialog instead of the native one', async () => {
    const { dialog } = await openDialog();
    expect(native).not.toHaveBeenCalled();
    expect(dialog.classList.contains('docx-revision-markup-dialog')).toBe(true);
    for (const name of [
      'insertions',
      'deletions',
      'changedLines',
      'trackMoves',
      'movedFrom',
      'movedTo',
      'cells',
      'trackFormatting',
      'formatting',
    ]) {
      field(dialog, name);
    }
    expect(dialog.querySelector('[data-docx-part="title"]')?.textContent?.trim()).toBe(
      'Track changes options'
    );
  });

  test('a draft change applies only on OK, and the dialog closes', async () => {
    const { view, editor, dialog } = await openDialog();
    const select = field(dialog, 'insertions').querySelector('select')!;
    select.value = 'italic';
    select.dispatchEvent(new Event('change'));
    await settle(view, 2);
    expect(editor.snapshot().revisionMarkup.insertions.mark).not.toBe('italic');
    expect(select.value).toBe('italic');

    dialog.querySelector<HTMLButtonElement>('[data-docx-part="apply"]')!.click();
    await settle(view, 3);
    expect(editor.snapshot().revisionMarkup.insertions.mark).toBe('italic');
    expect(document.querySelector('[data-docx-dialog="revisionMarkup"]')).toBeNull();
    expect(view.componentInstance.changes.at(-1)?.insertions.mark).toBe('italic');
  });

  test('Cancel drops the draft, and Reset restores the defaults in the draft only', async () => {
    const { view, editor, dialog } = await openDialog();
    const moves = field(dialog, 'trackMoves').querySelector<HTMLInputElement>('input')!;
    const movedTo = field(dialog, 'movedTo').querySelector('select')!;
    expect(movedTo.disabled).toBe(false);
    moves.checked = false;
    moves.dispatchEvent(new Event('change'));
    await settle(view, 2);
    // Moves show as insertions and deletions, so their styles are disabled.
    expect(movedTo.disabled).toBe(true);

    dialog.querySelector<HTMLButtonElement>('[data-docx-part="reset"]')!.click();
    await settle(view, 2);
    expect(moves.checked).toBe(true);
    expect(movedTo.disabled).toBe(false);

    dialog.querySelector<HTMLButtonElement>('[data-docx-part="cancel"]')!.click();
    await settle(view, 3);
    expect(document.querySelector('[data-docx-dialog="revisionMarkup"]')).toBeNull();
    expect(editor.snapshot().revisionMarkup.trackMoves).toBe(true);
    expect(view.componentInstance.changes).toHaveLength(0);
  });

  test('a color picker sets the draft color from a swatch', async () => {
    const { view, dialog } = await openDialog();
    const picker = field(dialog, 'deletions').querySelector<HTMLElement>(
      '.docx-revision-color-picker'
    )!;
    const trigger = picker.querySelector<HTMLButtonElement>('.docx-revision-color-trigger')!;
    const options = picker.querySelector<HTMLElement>('.docx-revision-color-options')!;
    expect(options.hidden).toBe(true);
    trigger.click();
    await settle(view, 2);
    expect(options.hidden).toBe(false);
    expect(trigger.getAttribute('aria-expanded')).toBe('true');
    options.querySelector<HTMLButtonElement>('[data-value="blue"]')!.click();
    await settle(view, 2);
    expect(options.hidden).toBe(true);
    expect(trigger.textContent).toContain('Blue');
  });
});
