// Task 7.1: the claims of packages/vue/test/navigation-goto.test.ts. Ctrl+G and the `openGoTo`
// command open the Go to tab. The name box filters and moves through the bookmarks. Enter jumps
// and gives focus to the document. An unknown name shows a message in the pane. The list
// follows the document, and a read-only document jumps too.
import { ChangeDetectionStrategy, Component, viewChild } from '@angular/core';
import type { ComponentFixture } from '@angular/core/testing';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test, vi } from 'vitest';
import { docx, run } from '../../testing/docx';
import { configureZoneless, engineOf, render, settle } from '../../testing/harness';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorRootDirective, type DocxEditorRootMode } from '../root.directive';
import { DocxEditorViewportComponent } from '../viewport.component';
import type { NavigationTab } from './navigation-pane';
import { DocxEditorNavigationComponent } from './navigation.component';

const mark = (id: number, name: string, text: string) =>
  `<w:bookmarkStart w:id="${id}" w:name="${name}"/>${run(text)}<w:bookmarkEnd w:id="${id}"/>`;

const SOURCE = docx(
  `<w:p>${mark(1, 'Intro', 'Opening')}</w:p>` +
    `<w:p>${mark(2, 'Section10', 'Tenth')}</w:p>` +
    `<w:p>${mark(3, 'Section2', 'Second')}</w:p>` +
    `<w:p>${mark(4, '_Toc1', 'Contents')}</w:p>`
);
const NO_BOOKMARKS = docx(`<w:p>${run('Plain')}</w:p>`);

interface GoToConfig {
  source?: Uint8Array;
  mode?: DocxEditorRootMode;
  defaultOpen?: boolean;
  defaultTab?: NavigationTab;
  goToShortcut?: boolean;
}

let config: GoToConfig = {};

@Component({
  selector: 'docx-spec-goto-host',
  imports: [
    DocxEditorRootDirective,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    DocxEditorNavigationComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes" [mode]="mode">
    <docx-editor-viewport>
      <docx-editor-content />
      <docx-editor-navigation
        [defaultOpen]="defaultOpen"
        [defaultTab]="defaultTab"
        [goToShortcut]="goToShortcut"
      />
    </docx-editor-viewport>
  </ng-container>`,
})
class GoToHostComponent {
  readonly bytes = config.source ?? SOURCE;
  readonly mode = config.mode;
  readonly defaultOpen = config.defaultOpen;
  readonly defaultTab = config.defaultTab;
  readonly goToShortcut = config.goToShortcut ?? true;
  readonly root = viewChild.required(DocxEditorRootDirective);

  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

interface Mounted {
  readonly fixture: ComponentFixture<GoToHostComponent>;
  readonly root: HTMLElement;
  readonly editor: () => DocxEditorInstance;
}

async function mountPane(next: GoToConfig = {}): Promise<Mounted> {
  config = next;
  const fixture = await render(GoToHostComponent);
  const root: HTMLElement = fixture.nativeElement;
  document.body.append(root);
  await settle(fixture);
  return { fixture, root, editor: () => fixture.componentInstance.editor() };
}

const openOnGoTo: GoToConfig = { defaultOpen: true, defaultTab: 'goto' };

const q = (root: ParentNode, selector: string) => root.querySelector(selector) as HTMLElement;
const nameBox = (root: ParentNode) =>
  q(root, '#docx-nav-panel-goto input[role="combobox"]') as HTMLInputElement;
const rowNames = (root: ParentNode) =>
  [...root.querySelectorAll('#docx-nav-panel-goto [role="option"] .docx-nav__result-text')].map(
    (node) => node.textContent
  );
const message = (root: ParentNode) => q(root, '#docx-nav-panel-goto [role="status"]').textContent;
const isOpen = (root: ParentNode) => q(root, '.docx-nav').getAttribute('data-open');

async function ctrlG(target: Element, view: Mounted): Promise<KeyboardEvent> {
  const event = new KeyboardEvent('keydown', {
    key: 'g',
    ctrlKey: true,
    bubbles: true,
    cancelable: true,
  });
  target.dispatchEvent(event);
  await settle(view.fixture);
  return event;
}

async function type(input: HTMLInputElement, value: string, view: Mounted): Promise<void> {
  input.value = value;
  input.dispatchEvent(new Event('input', { bubbles: true }));
  await settle(view.fixture, 1);
}

async function key(input: HTMLInputElement, name: string, view: Mounted): Promise<void> {
  input.dispatchEvent(new KeyboardEvent('keydown', { key: name, bubbles: true, cancelable: true }));
  await settle(view.fixture, 1);
}

const selectedText = (editor: DocxEditorInstance) => {
  const { anchor, head } = editor.surface!.state().selection;
  const paragraphs = editor.surface!.session.paragraphIds();
  return `${paragraphs.indexOf(anchor.paragraphId)}:${anchor.offset}-${head.offset}`;
};

function select(editor: DocxEditorInstance, end: number): void {
  const paragraphId = editor.surface!.session.paragraphIds()[0]!;
  editor.surface!.setSelection({
    anchor: { paragraphId, offset: 0 },
    head: { paragraphId, offset: end },
  });
}

beforeEach(() => {
  configureZoneless();
  // jsdom has no `scrollTo` and no `scrollIntoView`. A jump scrolls the pages.
  Element.prototype.scrollTo ??= () => {};
});
afterEach(() => {
  document.body.replaceChildren();
});

describe('Go to bookmark in the navigation pane', () => {
  test('Ctrl+G opens the pane on Go to with the name box focused', async () => {
    const view = await mountPane();
    // From the document: the engine keymap sends `openGoTo` to the pane.
    const pages = q(view.root, '.docx-pages');
    expect((await ctrlG(pages, view)).defaultPrevented).toBe(true);
    expect(isOpen(view.root)).toBe('true');
    expect(q(view.root, '#docx-nav-tab-goto').getAttribute('aria-selected')).toBe('true');
    expect(q(view.root, '#docx-nav-tab-goto').getAttribute('title')).toBe(
      'Go to a bookmark (Ctrl+G)'
    );
    expect(document.activeElement).toBe(nameBox(view.root));
  });

  test('the openGoTo command opens the tab, and a pane without the shortcut leaves Ctrl+G', async () => {
    const view = await mountPane({ goToShortcut: false });
    // The pages (the engine keymap) and the rest of the editor do not take the chord.
    expect((await ctrlG(q(view.root, '.docx-pages'), view)).defaultPrevented).toBe(false);
    const scroller = q(view.root, '.docx-editor__scroll-container');
    expect((await ctrlG(scroller, view)).defaultPrevented).toBe(false);
    expect(isOpen(view.root)).toBe('false');
    // The pane opened closed. The tab reads the bookmarks when it shows.
    expect(view.editor().exec({ type: 'openGoTo' })).toEqual({ ok: true, changed: false });
    await settle(view.fixture);
    expect(q(view.root, '#docx-nav-tab-goto').getAttribute('aria-selected')).toBe('true');
    expect(document.activeElement).toBe(nameBox(view.root));
    expect(rowNames(view.root)).toEqual(['Intro', 'Section2', 'Section10']);
  });

  test('lists visible bookmarks by name, numbers in order; hidden ones on request', async () => {
    const view = await mountPane(openOnGoTo);
    expect(rowNames(view.root)).toEqual(['Intro', 'Section2', 'Section10']);
    q(view.root, '#docx-nav-panel-goto input[type="checkbox"]').click();
    await settle(view.fixture, 1);
    expect(rowNames(view.root)).toEqual(['_Toc1', 'Intro', 'Section2', 'Section10']);
  });

  test('typing filters, the arrow keys move, and Enter jumps and hands focus back', async () => {
    const view = await mountPane(openOnGoTo);
    const focused = vi.spyOn(view.editor(), 'focus');
    const input = nameBox(view.root);
    input.focus();
    await type(input, 'sec', view);
    expect(rowNames(view.root)).toEqual(['Section2', 'Section10']);
    await key(input, 'ArrowDown', view);
    await key(input, 'ArrowDown', view);
    const active = input.getAttribute('aria-activedescendant')!;
    expect(view.root.querySelector(`[id="${active}"] .docx-nav__result-text`)?.textContent).toBe(
      'Section10'
    );
    await key(input, 'Enter', view);
    await settle(view.fixture);
    expect(selectedText(view.editor())).toBe('1:0-5');
    // jsdom cannot focus the pages, so the spec counts the calls to the editor.
    expect(focused).toHaveBeenCalled();
  });

  test('an unknown name says so in the pane and moves nothing', async () => {
    const view = await mountPane(openOnGoTo);
    const before = selectedText(view.editor());
    const input = nameBox(view.root);
    await type(input, 'Nowhere', view);
    expect(message(view.root)).toBe('No bookmarks match.');
    await key(input, 'Enter', view);
    expect(message(view.root)).toBe('No bookmark is named “Nowhere”.');
    expect(selectedText(view.editor())).toBe(before);
  });

  test('follows the document: a new bookmark appears, a deleted one goes', async () => {
    const view = await mountPane(openOnGoTo);
    const editor = view.editor();
    select(editor, 4);
    editor.exec({ type: 'insertBookmark', name: 'Added' });
    editor.exec({ type: 'deleteBookmark', name: 'Intro' });
    await settle(view.fixture);
    expect(rowNames(view.root)).toEqual(['Added', 'Section2', 'Section10']);
  });

  test('jumps in a read-only document', async () => {
    const view = await mountPane({ ...openOnGoTo, mode: 'view' });
    const input = nameBox(view.root);
    await type(input, 'section2', view);
    await key(input, 'Enter', view);
    expect(selectedText(view.editor())).toBe('2:0-6');
  });

  test('the highlight follows its bookmark when the rows move, and Home and End jump', async () => {
    const view = await mountPane(openOnGoTo);
    const input = nameBox(view.root);
    await key(input, 'ArrowDown', view);
    await key(input, 'ArrowDown', view);
    const highlighted = () =>
      view.root.querySelector(
        `[id="${input.getAttribute('aria-activedescendant')}"] .docx-nav__result-text`
      )?.textContent;
    expect(highlighted()).toBe('Section2');
    const editor = view.editor();
    select(editor, 2);
    editor.exec({ type: 'insertBookmark', name: 'Above' });
    await settle(view.fixture);
    expect(rowNames(view.root)).toEqual(['Above', 'Intro', 'Section2', 'Section10']);
    expect(highlighted()).toBe('Section2');
    await key(input, 'End', view);
    expect(highlighted()).toBe('Section10');
    await key(input, 'Home', view);
    expect(highlighted()).toBe('Above');
  });

  test('Enter with nothing typed asks for a name', async () => {
    const view = await mountPane(openOnGoTo);
    const input = nameBox(view.root);
    await key(input, 'Enter', view);
    expect(message(view.root)).toBe('Type a bookmark name, or pick one from the list.');
    await type(input, 'zzz', view);
    expect(input.getAttribute('aria-controls')).toBeNull();
  });

  test('Escape clears the search first, then closes the pane', async () => {
    const view = await mountPane(openOnGoTo);
    const input = nameBox(view.root);
    input.focus();
    await type(input, 'sec', view);
    await key(input, 'Escape', view);
    expect(input.value).toBe('');
    expect(rowNames(view.root)).toEqual(['Intro', 'Section2', 'Section10']);
    expect(isOpen(view.root)).toBe('true');
    await key(input, 'Escape', view);
    expect(isOpen(view.root)).toBe('false');
  });

  test('labels the list with its count, marks the match, and groups by place', async () => {
    const view = await mountPane(openOnGoTo);
    expect(q(view.root, '.docx-nav__goto-heading').textContent).toBe('Bookmarks3');
    const input = nameBox(view.root);
    await type(input, 'sec', view);
    expect(q(view.root, '.docx-nav__goto-heading').textContent).toBe('Bookmarks2 of 3');
    const matches = [...view.root.querySelectorAll('.docx-nav__goto-match')];
    expect(matches.map((node) => node.textContent)).toEqual(['Sec', 'Sec']);
    expect(view.root.querySelector('.docx-nav__goto-enter')).toBeNull();
    await key(input, 'ArrowDown', view);
    expect(view.root.querySelector('.docx-nav__goto-enter')).not.toBeNull();
    (view.root.querySelectorAll('.docx-nav__segment-input')[1] as HTMLElement).click();
    await settle(view.fixture, 1);
    const groups = [...view.root.querySelectorAll('[role="listbox"] [role="group"]')];
    expect(
      groups.map((group) => group.querySelector('.docx-nav__goto-group-label')?.textContent)
    ).toEqual(['Main text']);
  });

  test('a host Go To UI with its shortcut off keeps Ctrl+G from the pane and chrome too', async () => {
    const view = await mountPane({ defaultOpen: true, defaultTab: 'find' });
    let opened = 0;
    view.editor().setGoToChrome({ onRequest: () => (opened += 1), shortcut: false });
    expect((await ctrlG(q(view.root, '.docx-nav'), view)).defaultPrevented).toBe(false);
    const scroller = q(view.root, '.docx-editor__scroll-container');
    expect((await ctrlG(scroller, view)).defaultPrevented).toBe(false);
    expect(opened).toBe(0);
    expect(q(view.root, '#docx-nav-tab-goto').getAttribute('aria-selected')).toBe('false');
  });

  test('a document without bookmarks explains how to add one', async () => {
    const view = await mountPane({ ...openOnGoTo, source: NO_BOOKMARKS });
    expect(q(view.root, '.docx-nav__goto-empty-title').textContent).toBe(
      'This document has no bookmarks.'
    );
    expect(q(view.root, '.docx-nav__goto-add').textContent).toBe('Add a bookmark…');
    expect(view.root.querySelector('[role="listbox"]')).toBeNull();
  });
});
