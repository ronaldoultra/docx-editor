// Task 6.4: the claims of packages/vue/test/bookmark-dialog.test.ts, and the dialog claim of
// packages/vue/test/context-menu-target.test.ts.
import {
  ChangeDetectionStrategy,
  Component,
  Directive,
  input,
  signal,
  viewChild,
  type Type,
} from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { contextMenuPanel, pressKey, rightClick } from '../../testing/context-menu';
import { docx } from '../../testing/docx';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorContextMenuComponent } from '../context-menu/context-menu.component';
import { DocxEditorMenuComponent } from '../menu/menu-bar.component';
import type { DocxEditorPopups } from '../popups/popup-config';
import { DocxEditorRootDirective } from '../root.directive';
import { DocxEditorViewportComponent } from '../viewport.component';
import { DocxEditorBookmarkDialogComponent } from './bookmark-dialog.component';

const SOURCE = docx(
  '<w:p><w:r><w:t xml:space="preserve">Alpha </w:t></w:r><w:bookmarkStart w:id="1" w:name="Zeta"/>' +
    '<w:r><w:t>beta</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>' +
    '<w:p><w:bookmarkStart w:id="2" w:name="_Toc1"/><w:r><w:t>Delta</w:t></w:r>' +
    '<w:bookmarkEnd w:id="2"/><w:bookmarkStart w:id="3" w:name="alpha"/><w:bookmarkEnd w:id="3"/></w:p>'
);

const COPIES = docx(
  '<w:p><w:bookmarkStart w:id="1" w:name="Same"/><w:r><w:t>one</w:t></w:r>' +
    '<w:bookmarkEnd w:id="1"/><w:r><w:t xml:space="preserve"> </w:t></w:r>' +
    '<w:bookmarkStart w:id="2" w:name="SAME"/><w:r><w:t>two</w:t></w:r>' +
    '<w:bookmarkEnd w:id="2"/></w:p>'
);

/** A registry dialog. */
@Component({
  selector: 'spec-own-bookmark',
  template: `<div role="dialog" aria-label="Mine"></div>`,
})
class OwnBookmarkComponent {
  readonly closeHandler = input<() => void>();
}

@Directive()
abstract class Host {
  readonly bytes = signal<Uint8Array>(SOURCE);
  readonly popups = signal<DocxEditorPopups | undefined>(undefined);
  readonly root = viewChild.required(DocxEditorRootDirective);
  closes = 0;

  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

@Component({
  selector: 'spec-bookmark-menu',
  imports: [
    DocxEditorRootDirective,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    DocxEditorMenuComponent,
    DocxEditorContextMenuComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes()" [popups]="popups()">
    <div docxEditorMenu [overflow]="false"></div>
    <docx-editor-viewport>
      <docx-editor-content />
      <div docxEditorContextMenu></div>
    </docx-editor-viewport>
  </ng-container>`,
})
class MenuHostComponent extends Host {}

@Component({
  selector: 'spec-bookmark-standalone',
  imports: [
    DocxEditorRootDirective,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    DocxEditorBookmarkDialogComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes()">
    <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
    <docx-editor-bookmark-dialog (closed)="closes = closes + 1" />
  </ng-container>`,
})
class DialogHostComponent extends Host {}

interface Mounted {
  fixture: ComponentFixture<Host>;
  root: HTMLElement;
  editor: () => DocxEditorInstance;
  update: (action?: () => unknown) => Promise<void>;
}

async function mount(
  component: Type<Host>,
  options: { popups?: DocxEditorPopups; bytes?: Uint8Array } = {}
): Promise<Mounted> {
  const fixture = TestBed.createComponent(component);
  fixture.componentInstance.popups.set(options.popups);
  if (options.bytes) fixture.componentInstance.bytes.set(options.bytes);
  document.body.append(fixture.nativeElement);
  await settle(fixture);
  const update = async (action: () => unknown = () => {}) => {
    action();
    await settle(fixture, 2);
  };
  return {
    fixture,
    root: fixture.nativeElement,
    editor: () => fixture.componentInstance.editor(),
    update,
  };
}

/** Open the Insert menu from its trigger. */
async function openInsertMenu(view: Mounted): Promise<void> {
  const trigger = view.root.querySelector<HTMLButtonElement>(
    '[data-menu="insert"] .docx-menubar__trigger'
  )!;
  trigger.focus();
  await view.update(() =>
    trigger.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', bubbles: true }))
  );
}

const dialog = () => document.querySelector('[data-docx-dialog="bookmark"]');
const nameInput = () =>
  document.querySelector<HTMLInputElement>('[data-docx-dialog="bookmark"] input[type="text"]')!;
const list = () =>
  document.querySelector<HTMLSelectElement>('[data-docx-dialog="bookmark"] select')!;
const options = () => [...list().options].map((option) => option.value);
const message = () =>
  document
    .querySelector('[data-docx-dialog="bookmark"] [data-docx-part="error"]')!
    .textContent?.trim();

function control(label: string): HTMLInputElement {
  const owner = [...document.querySelectorAll('[data-docx-dialog="bookmark"] label')].find(
    (node) => node.textContent?.trim() === label
  );
  if (!owner) throw new Error(`no label ${label}`);
  return owner.querySelector('input')!;
}

function buttons(): HTMLButtonElement[] {
  return [...document.querySelectorAll<HTMLButtonElement>('[data-docx-dialog="bookmark"] button')];
}

function button(text: string): HTMLButtonElement {
  const found = buttons().find((node) => node.textContent?.trim() === text);
  if (!found) throw new Error(`no button ${text}`);
  return found;
}

function type(element: HTMLInputElement | HTMLSelectElement, value: string): void {
  element.value = value;
  element.dispatchEvent(new Event(element.localName === 'select' ? 'change' : 'input'));
}

const names = (editor: DocxEditorInstance) =>
  editor.query({ type: 'bookmarks' }).map((bookmark) => bookmark.name);

function select(editor: DocxEditorInstance, start: number, end = start): void {
  const surface = editor.surface!;
  const paragraphId = surface.session.paragraphIds()[0]!;
  surface.setSelection({
    anchor: { paragraphId, offset: start },
    head: { paragraphId, offset: end },
  });
}

beforeEach(() => {
  configureZoneless();
  // jsdom has no modal dialogs.
  HTMLDialogElement.prototype.showModal ??= function showModal(this: HTMLDialogElement) {
    this.setAttribute('open', '');
  };
});
afterEach(() => document.body.replaceChildren());

describe('the bookmark dialog', () => {
  test('the Insert menu opens the dialog, and Add bookmarks the selection and closes', async () => {
    const view = await mount(MenuHostComponent);
    select(view.editor(), 0, 5);
    await openInsertMenu(view);
    const row = view.root.querySelector<HTMLElement>('[data-slot="insert.bookmark"]')!;
    expect(row.getAttribute('aria-disabled')).not.toBe('true');
    await view.update(() => row.click());
    expect(dialog()).not.toBeNull();
    await view.update(() => type(nameInput(), 'Intro'));
    await view.update(() => button('Add').click());
    expect(dialog()).toBeNull();
    expect(names(view.editor())).toEqual(['Intro', 'Zeta', '_Toc1', 'alpha']);
    // The focus goes back to the menu trigger, which outlives the menu row.
    expect(document.activeElement).toBe(
      view.root.querySelector('[data-menu="insert"] .docx-menubar__trigger')
    );
    view.fixture.destroy();
  });

  test('the list sorts by name or location and shows hidden bookmarks on request', async () => {
    const view = await mount(DialogHostComponent);
    expect(options()).toEqual(['alpha', 'Zeta']);
    await view.update(() => control('Location').click());
    expect(options()).toEqual(['Zeta', 'alpha']);
    await view.update(() => control('Hidden bookmarks').click());
    expect(options()).toEqual(['Zeta', '_Toc1', 'alpha']);
    view.fixture.destroy();
  });

  test('invalid names disable Add and say why; an existing name explains the move', async () => {
    const view = await mount(DialogHostComponent);
    await view.update(() => type(nameInput(), '1st'));
    expect(button('Add').disabled).toBe(true);
    expect(message()).toBe('A bookmark name starts with a letter.');
    await view.update(() => type(nameInput(), 'two words'));
    expect(message()).toBe('Use only letters, digits, and underscores.');
    await view.update(() => type(nameInput(), '_hidden'));
    expect(button('Add').disabled).toBe(true);
    await view.update(() => type(nameInput(), 'ZETA'));
    expect(button('Add').disabled).toBe(false);
    expect(message()).toBe('A bookmark with this name exists. Add moves it to the selection.');
    expect(nameInput().maxLength).toBe(40);
    view.fixture.destroy();
  });

  test('Delete removes the picked bookmark, and Go To selects one and keeps the dialog', async () => {
    const view = await mount(DialogHostComponent);
    await view.update(() => type(list(), 'Zeta'));
    expect(nameInput().value).toBe('Zeta');
    await view.update(() => button('Go To').click());
    const selection = view.editor().surface!.state().selection;
    expect([selection.anchor.offset, selection.head.offset]).toEqual([6, 10]);
    expect(view.fixture.componentInstance.closes).toBe(0);
    expect(button('Close')).toBeTruthy();
    await view.update(() => button('Delete').click());
    expect(names(view.editor())).toEqual(['_Toc1', 'alpha']);
    expect(options()).toEqual(['alpha']);
    view.fixture.destroy();
  });

  test('Enter in the name field adds, and Cancel closes without a write', async () => {
    const view = await mount(DialogHostComponent);
    select(view.editor(), 0, 5);
    await view.update(() => type(nameInput(), 'Start'));
    await view.update(() =>
      nameInput().dispatchEvent(
        new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, cancelable: true })
      )
    );
    expect(names(view.editor())).toContain('Start');
    expect(view.fixture.componentInstance.closes).toBe(1);
    const revision = view.editor().getDocumentHandle().revision;
    await view.update(() => button('Cancel').click());
    expect(view.fixture.componentInstance.closes).toBe(2);
    expect(view.editor().getDocumentHandle().revision).toBe(revision);
    view.fixture.destroy();
  });

  test('Ctrl+Shift+F5 opens the dialog where the editor hosts its dialogs', async () => {
    const view = await mount(MenuHostComponent);
    const pages = view.root.querySelector<HTMLElement>('.docx-pages')!;
    select(view.editor(), 7);
    await settle(view.fixture);
    await view.update(() =>
      pages.dispatchEvent(
        new KeyboardEvent('keydown', {
          key: 'F5',
          ctrlKey: true,
          shiftKey: true,
          bubbles: true,
          cancelable: true,
        })
      )
    );
    expect(dialog()).not.toBeNull();
    expect(dialog()!.closest('.docx-content-mount')).not.toBeNull();
    // Opened inside a bookmark, the dialog names it.
    expect(nameInput().value).toBe('Zeta');
    view.fixture.destroy();
  });

  test('a dialog keeps the browser menu', async () => {
    const view = await mount(MenuHostComponent);
    await view.update(() => view.editor().exec({ type: 'openBookmarkDialog' }));
    const panel = dialog() as HTMLElement;
    expect(panel).not.toBeNull();
    expect((await rightClick(panel.querySelector('label')!)).defaultPrevented).toBe(false);
    expect((await rightClick(panel)).defaultPrevented).toBe(false);
    expect(contextMenuPanel(view.root)).toBeNull();
    await pressKey(panel, { key: 'Escape' });
    await settle(view.fixture);
    expect(dialog()).toBeNull();
    view.fixture.destroy();
  });

  test('the bookmark popup is replaceable, can be turned off, and opens by command', async () => {
    const mine = await mount(MenuHostComponent, { popups: { bookmark: OwnBookmarkComponent } });
    let opened = false;
    await mine.update(() => (opened = mine.editor().exec({ type: 'openBookmarkDialog' }).ok));
    expect(opened).toBe(true);
    expect(document.querySelector('[aria-label="Mine"]')).not.toBeNull();
    expect(dialog()).toBeNull();
    mine.fixture.destroy();
    document.body.replaceChildren();

    const off = await mount(MenuHostComponent, { popups: { bookmark: false } });
    expect(off.editor().can({ type: 'openBookmarkDialog' })).toMatchObject({
      ok: false,
      code: 'unsupported',
    });
    await openInsertMenu(off);
    const row = off.root.querySelector<HTMLElement>('[data-slot="insert.bookmark"]')!;
    expect(row.getAttribute('aria-disabled')).toBe('true');
    // An entry that turns back on registers the dialog again.
    await off.update(() => off.fixture.componentInstance.popups.set({}));
    expect(off.editor().can({ type: 'openBookmarkDialog' }).ok).toBe(true);
    off.fixture.destroy();
  });

  test('a name with copies says so, and Keep first removes them', async () => {
    const view = await mount(DialogHostComponent, { bytes: COPIES });
    await view.update(() => type(list(), 'Same'));
    expect(message()).toBe('1 other place uses this name. Links and Go To use the first.');
    await view.update(() => button('Keep first').click());
    expect(view.editor().query({ type: 'bookmarks' })).toMatchObject([
      { name: 'Same', duplicates: 0 },
    ]);
    expect(buttons().some((node) => node.textContent?.trim() === 'Keep first')).toBe(false);
    view.fixture.destroy();
  });
});
