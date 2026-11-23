// Task 9.2: the claims of packages/vue/test/notes-context-menu.test.ts, and the note popup claim
// of packages/vue/test/popup-config.test.ts.
import {
  ChangeDetectionStrategy,
  Component,
  input,
  viewChild,
  viewChildren,
  type Type,
} from '@angular/core';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import * as publicApi from '../../public-api';
import { notesDocx } from '../../testing/docx';
import { configureZoneless, engineOf, render, settle } from '../../testing/harness';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorComponent } from '../docx-editor.component';
import type { DocxEditorPopups } from '../popups/popup-config';
import { DocxEditorRootDirective } from '../root.directive';
import { DocxEditorViewportComponent } from '../viewport.component';
import { DocxEditorNotePreviewComponent } from './note-preview.component';
import { DocxEditorNotePropertiesDialogComponent } from './note-properties-dialog.component';
import { DocxEditorNotesChromeComponent } from './notes-chrome.component';
import { DocxEditorNotesContextMenuComponent } from './notes-context-menu.component';

const SOURCE = notesDocx();

@Component({
  selector: 'spec-notes-packaged',
  imports: [DocxEditorComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor [document]="bytes" [popups]="popups" />`,
})
class PackagedHostComponent {
  readonly bytes = SOURCE;
  popups: DocxEditorPopups | undefined = undefined;
  readonly packaged = viewChild.required(DocxEditorComponent);
  editor(): DocxEditorInstance {
    return engineOf(this.packaged().getEditor());
  }
}

@Component({
  selector: 'spec-notes-no-menu',
  imports: [DocxEditorComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor [document]="bytes" [popups]="{ notesContextMenu: false }" />`,
})
class NoMenuHostComponent {
  readonly bytes = SOURCE;
}

/** A custom note menu: a button with the owner and the scope id, which closes the menu. */
@Component({
  selector: 'spec-note-owner',
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<button type="button" [attr.data-note-owner]="owner()" (click)="closeHandler()()">
    {{ scopeId() }}
  </button>`,
})
class NoteOwnerComponent {
  readonly owner = input(0);
  readonly scopeId = input('');
  readonly closeHandler = input<() => void>(() => undefined);
}

@Component({
  selector: 'spec-notes-two-roots',
  imports: [
    DocxEditorRootDirective,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    DocxEditorNotesChromeComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `
    @for (id of ids; track id) {
      <div [attr.data-root]="id">
        <ng-container
          docxEditorRoot
          [document]="bytes"
          mode="edit"
          [popups]="{ notesContextMenu: { component: owner, inputs: { owner: id } } }"
        >
          <docx-editor-viewport>
            <docx-editor-notes-chrome />
            <docx-editor-content />
          </docx-editor-viewport>
        </ng-container>
      </div>
    }
  `,
})
class TwoRootsHostComponent {
  readonly bytes = SOURCE;
  readonly ids = [1, 2];
  readonly owner = NoteOwnerComponent;
  readonly roots = viewChildren(DocxEditorRootDirective);
}

async function mount<T>(component: Type<T>) {
  const fixture = await render(component);
  const container: HTMLElement = fixture.nativeElement;
  document.body.append(container);
  await settle(fixture);
  return { fixture, container, settle: () => settle(fixture) };
}

const noteArea = (container: HTMLElement, scopeId: string) =>
  container.querySelector<HTMLElement>(`[data-docx-note][data-docx-note-scope="${scopeId}"]`)!;
const noteMenu = (container: HTMLElement) =>
  container.querySelector<HTMLElement>('[data-testid="docx-notes-menu"]');
const documentMenu = (container: HTMLElement) =>
  container.ownerDocument.querySelector('.docx-contextmenu');

function rightClick(target: Element): MouseEvent {
  const event = new MouseEvent('contextmenu', {
    bubbles: true,
    cancelable: true,
    clientX: 40,
    clientY: 40,
  });
  target.dispatchEvent(event);
  return event;
}

beforeEach(() => configureZoneless());
afterEach(() => document.body.replaceChildren());

describe('<docx-editor-notes-chrome>', () => {
  test('is public', () => {
    expect(publicApi.DocxEditorNotesChromeComponent).toBe(DocxEditorNotesChromeComponent);
    expect(publicApi.DocxEditorNotesContextMenuComponent).toBe(DocxEditorNotesContextMenuComponent);
    expect(publicApi.DocxEditorNotePreviewComponent).toBe(DocxEditorNotePreviewComponent);
    expect(publicApi.DocxEditorNotePropertiesDialogComponent).toBe(
      DocxEditorNotePropertiesDialogComponent
    );
    expect(typeof publicApi.injectNoteScopeState).toBe('function');
    expect(typeof publicApi.injectNotePropertiesState).toBe('function');
  });

  test('a right-click in the note being edited opens the document menu only', async () => {
    const view = await mount(PackagedHostComponent);
    view.fixture.componentInstance.editor().setActiveScope({ kind: 'note', id: 'footnote:1' });
    await view.settle();
    rightClick(noteArea(view.container, 'footnote:1'));
    await view.settle();
    expect(noteMenu(view.container)).toBeNull();
    expect(documentMenu(view.container)).not.toBeNull();
  });

  test('a right-click on a note that is not being edited opens the note menu only', async () => {
    const view = await mount(PackagedHostComponent);
    view.fixture.componentInstance.editor().setActiveScope({ kind: 'note', id: 'footnote:1' });
    await view.settle();
    rightClick(noteArea(view.container, 'footnote:2'));
    await view.settle();
    expect(noteMenu(view.container)).not.toBeNull();
    expect(documentMenu(view.container)).toBeNull();
  });

  test('a right-click on a reference mark opens the note menu, visible to assistive technology', async () => {
    const view = await mount(PackagedHostComponent);
    rightClick(view.container.querySelector('[data-docx-note-ref]')!);
    await view.settle();
    expect(noteMenu(view.container)).not.toBeNull();
    expect(documentMenu(view.container)).toBeNull();
    expect(noteMenu(view.container)!.closest('[aria-hidden="true"]')).toBeNull();
  });

  test('the note menu closes on a press outside, on Escape, and on a scroll', async () => {
    const view = await mount(PackagedHostComponent);
    const area = noteArea(view.container, 'footnote:1');

    rightClick(area);
    await view.settle();
    expect(noteMenu(view.container)).not.toBeNull();
    // jsdom has no `PointerEvent`.
    view.container
      .querySelector('.docx-pages')!
      .dispatchEvent(new MouseEvent('pointerdown', { bubbles: true, cancelable: true }));
    await view.settle();
    expect(noteMenu(view.container)).toBeNull();

    rightClick(area);
    await view.settle();
    document.body.dispatchEvent(
      new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true })
    );
    await view.settle();
    expect(noteMenu(view.container)).toBeNull();

    rightClick(area);
    await view.settle();
    view.container
      .querySelector('.docx-editor__scroll-container')!
      .dispatchEvent(new Event('scroll'));
    await view.settle();
    expect(noteMenu(view.container)).toBeNull();
  });

  test('the note menu is a styled, keyboard-operable list that closes when it opens a dialog', async () => {
    const view = await mount(PackagedHostComponent);
    rightClick(noteArea(view.container, 'footnote:1'));
    await view.settle();
    const menu = noteMenu(view.container)!;
    expect(menu.classList.contains('docx-notes-menu')).toBe(true);
    expect(menu.getAttribute('aria-label')).toBe('Note actions');
    const items = [...menu.querySelectorAll<HTMLButtonElement>('[role="menuitem"]')];
    expect(items.every((item) => item.classList.contains('docx-hf-chrome__menu-item'))).toBe(true);

    const enabled = items.filter((item) => !item.disabled);
    expect(document.activeElement).toBe(enabled[0]!);
    menu.dispatchEvent(
      new KeyboardEvent('keydown', { key: 'End', bubbles: true, cancelable: true })
    );
    await view.settle();
    expect(document.activeElement).toBe(enabled.at(-1)!);

    view.container
      .querySelector<HTMLElement>('[data-testid="docx-notes-menu-properties"]')!
      .click();
    await view.settle();
    expect(noteMenu(view.container)).toBeNull();
    expect(
      view.container.querySelector('[data-testid="docx-notes-properties-dialog"]')
    ).not.toBeNull();
  });

  test('the menu deletes the note through the engine', async () => {
    const view = await mount(PackagedHostComponent);
    const references = () => view.container.querySelectorAll('[data-docx-note-ref]').length;
    expect(references()).toBe(2);
    rightClick(noteArea(view.container, 'footnote:2'));
    await view.settle();
    const remove = view.container.querySelector<HTMLButtonElement>(
      '[data-testid="docx-notes-menu-delete"]'
    )!;
    expect(remove.disabled).toBe(false);
    remove.click();
    await view.settle();
    expect(noteMenu(view.container)).toBeNull();
    expect(noteArea(view.container, 'footnote:2')).toBeNull();
    expect(references()).toBe(1);
  });

  test('a click on a reference mark opens its note and shows the note bar', async () => {
    const view = await mount(PackagedHostComponent);
    const editor = view.fixture.componentInstance.editor();
    const chrome = view.container.querySelector('[data-testid="docx-notes-chrome"]')!;
    expect(chrome.getAttribute('aria-hidden')).toBe('true');
    view.container.querySelector<HTMLElement>('[data-docx-note-ref]')!.click();
    await view.settle();
    expect(editor.getActiveScope()).toEqual({ kind: 'note', id: 'footnote:1' });
    const banner = view.container.querySelector('[data-testid="docx-notes-banner"]')!;
    expect(banner.getAttribute('data-note-scope')).toBe('footnote:1');
    expect(banner.textContent).toContain('Footnote 1');
    expect(chrome.getAttribute('aria-hidden')).toBeNull();

    view.container.querySelector<HTMLElement>('[data-testid="docx-notes-options"]')!.click();
    await view.settle();
    view.container.querySelector<HTMLElement>('[data-testid="docx-notes-close"]')!.click();
    await view.settle();
    expect(editor.getActiveScope()).toEqual({ kind: 'body' });
    expect(view.container.querySelector('[data-testid="docx-notes-banner"]')).toBeNull();
  });

  test('the properties dialog applies the note numbering, and Escape closes it', async () => {
    const view = await mount(PackagedHostComponent);
    const editor = view.fixture.componentInstance.editor();
    rightClick(noteArea(view.container, 'footnote:1'));
    await view.settle();
    view.container
      .querySelector<HTMLElement>('[data-testid="docx-notes-menu-properties"]')!
      .click();
    await view.settle();
    const dialog = () =>
      view.container.querySelector<HTMLElement>('[data-testid="docx-notes-properties-dialog"]');
    const position = dialog()!.querySelector<HTMLSelectElement>(
      '[data-testid="docx-notes-endnote-position"]'
    )!;
    expect(position.value).toBe('docEnd');
    position.value = 'sectEnd';
    position.dispatchEvent(new Event('change'));
    dialog()!.querySelector<HTMLElement>('[data-testid="docx-notes-properties-apply"]')!.click();
    await view.settle();
    expect(dialog()).toBeNull();
    expect(editor.getNotePropertiesState()?.endnote.resolved.pos).toBe('sectEnd');

    view.container.querySelector<HTMLElement>('[data-docx-note-ref]')!.click();
    await view.settle();
    view.container.querySelector<HTMLElement>('[data-testid="docx-notes-options"]')!.click();
    await view.settle();
    view.container.querySelector<HTMLElement>('[data-testid="docx-notes-properties"]')!.click();
    await view.settle();
    expect(document.activeElement?.closest('[data-testid="docx-notes-properties-dialog"]')).toBe(
      dialog()
    );
    dialog()!.dispatchEvent(
      new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true })
    );
    await view.settle();
    expect(dialog()).toBeNull();
  });

  test('a false notesContextMenu entry leaves the press to the document menu', async () => {
    const view = await mount(NoMenuHostComponent);
    rightClick(view.container.querySelector('[data-docx-note-ref]')!);
    await view.settle();
    expect(noteMenu(view.container)).toBeNull();
    expect(documentMenu(view.container)).not.toBeNull();
  });

  test('note popup callbacks stay within the editor that receives the gesture', async () => {
    const view = await mount(TwoRootsHostComponent);
    const scroller = (id: number) =>
      view.container.querySelector(`[data-root="${id}"] .docx-editor__scroll-container`)!;
    const trigger = document.createElement('span');
    trigger.dataset.docxNoteScope = 'footnote:1';
    trigger.textContent = 'Note';
    scroller(2).append(trigger);
    trigger.dispatchEvent(
      new MouseEvent('contextmenu', { bubbles: true, cancelable: true, clientX: 20, clientY: 30 })
    );
    await view.settle();
    expect(view.container.querySelector('[data-note-owner="1"]')).toBeNull();
    const owned = view.container.querySelectorAll<HTMLButtonElement>('[data-note-owner="2"]');
    expect(owned.length).toBe(1);
    expect(owned[0]!.textContent?.trim()).toBe('footnote:1');
    owned[0]!.click();
    await view.settle();
    expect(view.container.querySelector('[data-note-owner]')).toBeNull();
  });
});
