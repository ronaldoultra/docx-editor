// Task 7.1: the claims of packages/vue/test/navigation-pane-host.test.ts. The navigation pane in a
// composed host: a root and a viewport, with the pane in the viewport. The packaged-editor claim
// ("works in the packaged editor from the pages and from the toolbar") moves to task 7.3, with
// the `navigation` input of `<docx-editor>`.
import { ChangeDetectionStrategy, Component, signal, viewChild } from '@angular/core';
import type { ComponentFixture } from '@angular/core/testing';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { ptBR } from '@docx-editor.dev/core/i18n';
import { afterAll, afterEach, beforeAll, beforeEach, describe, expect, test, vi } from 'vitest';
import { docx, stylesDocx } from '../../testing/docx';
import { configureZoneless, engineOf, render, settle } from '../../testing/harness';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorRootDirective, type DocxEditorTranslate } from '../root.directive';
import { DocxEditorToolbarComponent } from '../toolbar/toolbar.component';
import { DocxToolbarAlignmentComponent } from '../toolbar/toolbar-paragraph.component';
import { DocxEditorViewportComponent } from '../viewport.component';
import { inertBehindPane } from './navigation-keys';
import {
  NAVIGATION_PANE_MIN_PAGE_ROOM,
  navigationPaneOverlays,
  navigationPaneReservation,
} from './navigation-geometry';
import type { NavigationTab } from './navigation-pane';
import { DocxEditorNavigationComponent } from './navigation.component';

const heading = (text: string) =>
  `<w:p><w:pPr><w:pStyle w:val="H1"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
const STYLES = '<w:style w:type="paragraph" w:styleId="H1"><w:name w:val="heading 1"/></w:style>';
const SOURCE = stylesDocx(
  STYLES,
  heading('First') + '<w:p><w:r><w:t>alpha beta</w:t></w:r></w:p>' + heading('Second')
);
// A Letter portrait section, then a Letter landscape one (11 in = 1056 px wide).
const MIXED = docx(
  '<w:p><w:pPr><w:sectPr><w:pgSz w:w="12240" w:h="15840"/></w:sectPr></w:pPr>' +
    '<w:r><w:t>portrait</w:t></w:r></w:p>' +
    '<w:p><w:r><w:t>landscape</w:t></w:r></w:p>' +
    '<w:sectPr><w:pgSz w:w="15840" w:h="12240" w:orient="landscape"/></w:sectPr>'
);

// jsdom lays nothing out. The scroll container reports chosen sizes.
let scrollerWidth = 1600;
const scrollerHeight = 700;
const restore: (() => void)[] = [];

function stub(property: 'clientWidth' | 'clientHeight', value: () => number) {
  let owner: object = Element.prototype;
  let original: PropertyDescriptor | undefined;
  for (const proto of [Element.prototype, HTMLElement.prototype] as object[]) {
    const descriptor = Object.getOwnPropertyDescriptor(proto, property);
    if (descriptor) {
      owner = proto;
      original = descriptor;
      break;
    }
  }
  Object.defineProperty(owner, property, {
    configurable: true,
    get(this: Element) {
      if (this.classList?.contains('docx-editor__scroll-container')) return value();
      return original?.get ? (original.get.call(this) as number) : 0;
    },
  });
  restore.push(() => {
    if (original) Object.defineProperty(owner, property, original);
  });
}

beforeAll(() => {
  // jsdom has no `scrollTo`. A heading pick scrolls the pages to the heading.
  if (typeof Element.prototype.scrollTo !== 'function') {
    Element.prototype.scrollTo = () => {};
    restore.push(() => {
      delete (Element.prototype as { scrollTo?: unknown }).scrollTo;
    });
  }
  stub('clientWidth', () => scrollerWidth);
  stub('clientHeight', () => scrollerHeight);
});
afterAll(() => {
  for (const undo of restore) undo();
});

/** The inputs of one test. `undefined` leaves an input unbound. */
interface PaneConfig {
  source?: Uint8Array;
  translate?: DocxEditorTranslate;
  t?: DocxEditorTranslate;
  defaultOpen?: boolean;
  defaultTab?: NavigationTab;
  open?: boolean;
  tab?: NavigationTab;
  toggle?: boolean;
  findShortcut?: boolean;
  onOpenChange?: (open: boolean) => void;
  onTabChange?: (tab: NavigationTab) => void;
  toolbar?: boolean;
}

let config: PaneConfig = {};

@Component({
  selector: 'docx-spec-navigation-host',
  imports: [
    DocxEditorRootDirective,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    DocxEditorNavigationComponent,
    DocxEditorToolbarComponent,
    DocxToolbarAlignmentComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes" [translate]="translate">
    @if (toolbar) {
      <fieldset docxEditorToolbar [preset]="false" [overflow]="false">
        <div docxToolbarAlignment></div>
      </fieldset>
    }
    <docx-editor-viewport>
      <docx-editor-content />
      @if (shown()) {
        <docx-editor-navigation
          [t]="t()"
          [toggle]="toggle"
          [findShortcut]="findShortcut()"
          [defaultOpen]="defaultOpen"
          [defaultTab]="defaultTab"
          [open]="open()"
          [tab]="tab()"
          (openChange)="openChange($event)"
          (tabChange)="tabChange($event)"
        />
      }
    </docx-editor-viewport>
  </ng-container>`,
})
class NavigationHostComponent {
  readonly bytes = config.source ?? SOURCE;
  readonly translate = config.translate;
  readonly toolbar = config.toolbar ?? false;
  readonly toggle = config.toggle ?? true;
  readonly defaultOpen = config.defaultOpen;
  readonly defaultTab = config.defaultTab;
  readonly t = signal(config.t);
  readonly findShortcut = signal(config.findShortcut ?? true);
  readonly open = signal(config.open);
  readonly tab = signal(config.tab);
  readonly shown = signal(true);
  readonly root = viewChild.required(DocxEditorRootDirective);

  openChange(next: boolean): void {
    config.onOpenChange?.call(this, next);
  }

  tabChange(next: NavigationTab): void {
    config.onTabChange?.call(this, next);
  }

  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

interface Mounted {
  readonly fixture: ComponentFixture<NavigationHostComponent>;
  readonly host: NavigationHostComponent;
  readonly root: HTMLElement;
}

const mounted: HTMLElement[] = [];

async function mountPane(next: PaneConfig = {}): Promise<Mounted> {
  config = next;
  const fixture = await render(NavigationHostComponent);
  const root: HTMLElement = fixture.nativeElement;
  document.body.append(root);
  mounted.push(root);
  await settle(fixture);
  return { fixture, host: fixture.componentInstance, root };
}

const q = (root: ParentNode, selector: string) => root.querySelector(selector) as HTMLElement;
const nav = (root: ParentNode) => q(root, '.docx-nav');
const scrollerOf = (root: ParentNode) => q(root, '.docx-editor__scroll-container');
const findInput = (root: ParentNode) => q(root, '#docx-nav-panel-find .docx-nav__search-input');

async function ctrlF(
  target: Element,
  view: Mounted,
  init: KeyboardEventInit = { ctrlKey: true }
): Promise<KeyboardEvent> {
  const event = new KeyboardEvent('keydown', {
    key: 'f',
    bubbles: true,
    cancelable: true,
    ...init,
  });
  target.dispatchEvent(event);
  await settle(view.fixture);
  return event;
}

async function escape(target: Element, view: Mounted): Promise<void> {
  target.dispatchEvent(
    new KeyboardEvent('keydown', { key: 'Escape', bubbles: true, cancelable: true })
  );
  await settle(view.fixture);
}

async function click(element: HTMLElement, view: Mounted): Promise<void> {
  element.click();
  await settle(view.fixture);
}

/**
 * The core stylesheet source. The builder bundles specs for the browser, so `node:fs` loads at
 * run time, where the specs run in Node.
 */
async function readCoreStylesheet(): Promise<string> {
  const fs = (await import(/* @vite-ignore */ ['node', 'fs'].join(':'))) as {
    readFileSync(path: string, encoding: 'utf8'): string;
  };
  const cwd = (globalThis as unknown as { process: { cwd(): string } }).process.cwd();
  const base = cwd.replaceAll('\\', '/').replace(/\/packages\/angular\/?$/, '');
  return fs.readFileSync(`${base}/packages/core/src/styles/editor.css`, 'utf8');
}

/** A resolver over the Brazilian Portuguese catalog, as a host gives it to the root. */
function portugueseTranslate(key: string, params: Record<string, string | number> = {}): string {
  let node: unknown = ptBR;
  for (const part of key.split('.')) {
    node = node && typeof node === 'object' ? (node as Record<string, unknown>)[part] : null;
  }
  if (typeof node !== 'string') return key;
  return node.replace(/\{(\w+)\}/g, (match, name: string) =>
    name in params ? String(params[name]) : match
  );
}

function onMac(): () => void {
  Object.defineProperty(navigator, 'platform', { configurable: true, value: 'MacIntel' });
  return () => {
    delete (navigator as unknown as { platform?: string }).platform;
  };
}

beforeEach(() => {
  configureZoneless();
  scrollerWidth = 1600;
});
afterEach(() => {
  for (const root of mounted.splice(0)) root.remove();
  document.body.replaceChildren();
});

describe('the pane in the documented composition', () => {
  test('sits in the scroll container as a sticky strip sized to the viewport', async () => {
    const view = await mountPane();
    const pane = nav(view.root);
    expect(pane.parentElement).toBe(scrollerOf(view.root));
    expect(pane.style.getPropertyValue('--docx-nav-block-size')).toBe(`${scrollerHeight}px`);
    expect(pane.style.getPropertyValue('--docx-nav-inline-size')).toBe(`${scrollerWidth}px`);

    const css = await readCoreStylesheet();
    const style = document.createElement('style');
    style.textContent = css;
    document.head.appendChild(style);
    try {
      // Sticky keeps it on the scrollport. Absolute would carry it off with the pages.
      expect(getComputedStyle(pane).position).toBe('sticky');
      expect(getComputedStyle(pane).height).toBe('0px');
    } finally {
      style.remove();
    }
  });
});

describe('Ctrl/Cmd+F', () => {
  test('opens an uncontrolled pane on Find and focuses the query', async () => {
    const view = await mountPane();
    const scroller = scrollerOf(view.root);
    scroller.focus();
    const event = await ctrlF(scroller, view);
    expect(event.defaultPrevented).toBe(true);
    expect(nav(view.root).getAttribute('data-open')).toBe('true');
    expect(q(view.root, '#docx-nav-tab-find').getAttribute('aria-selected')).toBe('true');
    expect(document.activeElement).toBe(findInput(view.root));
  });

  test('refocuses the query of a pane already open on Find', async () => {
    const view = await mountPane({ defaultOpen: true, defaultTab: 'find' });
    const scroller = scrollerOf(view.root);
    scroller.focus();
    expect(document.activeElement).toBe(scroller);
    await ctrlF(scroller, view);
    expect(document.activeElement).toBe(findInput(view.root));
  });

  test('takes only the platform modifier: Cmd on macOS, Ctrl elsewhere', async () => {
    const view = await mountPane();
    const scroller = scrollerOf(view.root);
    // Not an Apple platform (the test environment): Meta is the system key.
    expect((await ctrlF(scroller, view, { metaKey: true })).defaultPrevented).toBe(false);
    const undo = onMac();
    try {
      // On macOS, Ctrl+F moves the caret forward one character. The text keeps it.
      expect((await ctrlF(scroller, view, { ctrlKey: true })).defaultPrevented).toBe(false);
      expect(nav(view.root).getAttribute('data-open')).toBe('false');
      expect((await ctrlF(scroller, view, { metaKey: true })).defaultPrevented).toBe(true);
    } finally {
      undo();
    }
    await settle(view.fixture);
    expect(nav(view.root).getAttribute('data-open')).toBe('true');
  });

  test('drops a request the controlled host declined, so a later open does not steal focus', async () => {
    // The host ignores the request to open.
    const view = await mountPane({ open: false, onOpenChange: () => {} });
    await click(q(view.root, '.docx-nav__toggle'), view);
    expect(nav(view.root).getAttribute('data-open')).toBe('false');
    const outside = document.createElement('button');
    document.body.appendChild(outside);
    outside.focus();
    // The host opens the pane later, for its own reasons: focus stays where it was.
    view.host.open.set(true);
    await settle(view.fixture);
    expect(nav(view.root).getAttribute('data-open')).toBe('true');
    expect(document.activeElement).toBe(outside);
  });

  test('drives a controlled pane through its outputs and focuses once the host opens it', async () => {
    const seen: string[] = [];
    const view = await mountPane({
      open: false,
      tab: 'headings',
      onOpenChange(this: NavigationHostComponent, next) {
        seen.push(`open:${next}`);
        this.open.set(next);
      },
      onTabChange(this: NavigationHostComponent, next) {
        seen.push(`tab:${next}`);
        this.tab.set(next);
      },
    });
    await ctrlF(scrollerOf(view.root), view);
    expect(seen).toEqual(['tab:find', 'open:true']);
    expect(document.activeElement).toBe(findInput(view.root));
  });

  test('leaves the chord alone outside this editor and in another editor', async () => {
    const outside = document.createElement('button');
    document.body.appendChild(outside);
    const a = await mountPane();
    const b = await mountPane({ toggle: false });
    outside.focus();
    expect((await ctrlF(outside, a)).defaultPrevented).toBe(false);
    expect(nav(a.root).getAttribute('data-open')).toBe('false');
    expect(nav(b.root).getAttribute('data-open')).toBe('false');

    await ctrlF(scrollerOf(b.root), b);
    await settle(a.fixture);
    expect(nav(a.root).getAttribute('data-open')).toBe('false');
    expect(nav(b.root).getAttribute('data-open')).toBe('true');
  });

  test('findShortcut: false leaves the chord to the browser and the disc does not name it', async () => {
    const view = await mountPane({ findShortcut: false });
    expect((await ctrlF(scrollerOf(view.root), view)).defaultPrevented).toBe(false);
    expect(nav(view.root).getAttribute('data-open')).toBe('false');
    const disc = q(view.root, '.docx-nav__toggle');
    expect(disc.hasAttribute('aria-keyshortcuts')).toBe(false);
    expect(disc.getAttribute('title')).toBe('Navigation');
  });

  test('is named on the disc', async () => {
    const view = await mountPane();
    const disc = q(view.root, '.docx-nav__toggle');
    expect(disc.getAttribute('title')).toBe('Navigation (Ctrl+F)');
    expect(disc.getAttribute('aria-keyshortcuts')).toBe('Control+F');
  });
});

describe('the disc', () => {
  test('on macOS in another language, names Cmd+F, never the translated Ctrl spelling', async () => {
    const undo = onMac();
    try {
      const view = await mountPane({ translate: portugueseTranslate });
      const disc = q(view.root, '.docx-nav__toggle');
      expect(disc.getAttribute('aria-label')).toBe(portugueseTranslate('navigation.openAriaLabel'));
      expect(disc.getAttribute('title')).toBe(
        `${portugueseTranslate('navigation.openTitle')} (⌘+F)`
      );
      expect(disc.getAttribute('title')).not.toContain('Ctrl');
      expect(disc.getAttribute('aria-keyshortcuts')).toBe('Meta+F');
    } finally {
      undo();
    }
  });

  test('follows findShortcut and t when they change at runtime', async () => {
    const view = await mountPane();
    const disc = () => q(view.root, '.docx-nav__toggle');
    expect(disc().getAttribute('aria-keyshortcuts')).toBe('Control+F');
    expect(disc().getAttribute('title')).toBe('Navigation (Ctrl+F)');
    view.host.findShortcut.set(false);
    await settle(view.fixture);
    expect(disc().hasAttribute('aria-keyshortcuts')).toBe(false);
    expect(disc().getAttribute('title')).toBe('Navigation');
    view.host.t.set((key) => `x:${key}`);
    await settle(view.fixture);
    expect(disc().getAttribute('aria-label')).toBe('x:navigation.openAriaLabel');
  });
});

describe('focus', () => {
  test('the disc moves focus into Headings, and the close arrow returns it to the disc', async () => {
    const view = await mountPane();
    await click(q(view.root, '.docx-nav__toggle'), view);
    const first = q(view.root, '#docx-nav-panel-headings .docx-nav__heading');
    expect(first.textContent).toBe('First');
    // Heading text is isolated, so a left-to-right heading reads in order in a right-to-left pane.
    expect(first.querySelector('bdi')?.textContent).toBe('First');
    expect(document.activeElement).toBe(first);
    await click(q(view.root, '.docx-nav__close'), view);
    expect(nav(view.root).getAttribute('data-open')).toBe('false');
    expect(document.activeElement).toBe(q(view.root, '.docx-nav__toggle'));
  });

  test('Escape closes the pane and returns focus to the element that opened it', async () => {
    const view = await mountPane();
    const scroller = scrollerOf(view.root);
    scroller.focus();
    await ctrlF(scroller, view);
    const input = findInput(view.root);
    expect(document.activeElement).toBe(input);
    await escape(input, view);
    expect(nav(view.root).getAttribute('data-open')).toBe('false');
    expect(document.activeElement).toBe(scroller);
  });
});

describe('focus return without scrolling', () => {
  test('a host that removes the pane on close still gets focus back', async () => {
    const view = await mountPane({
      onOpenChange(this: NavigationHostComponent, next) {
        if (!next) this.shown.set(false);
      },
    });
    const focused = vi.spyOn(view.host.editor(), 'focus');
    const button = q(view.root, '.docx-nav__toggle');
    button.focus();
    await click(button, view);
    await click(q(view.root, '.docx-nav__close'), view);
    expect(view.root.querySelector('.docx-nav')).toBeNull();
    // The disc went with the pane: focus goes back to the document, not to the body. jsdom
    // cannot focus the pages, so the spec counts the calls to the editor.
    expect(focused).toHaveBeenCalled();
  });

  test('Ctrl+F from the pages, then Escape, refocuses the pages without scrolling', async () => {
    const view = await mountPane();
    const pages = q(view.root, '.docx-pages');
    expect(pages).not.toBeNull();
    // jsdom focuses only elements with a tab index.
    pages.tabIndex = -1;
    pages.focus({ preventScroll: true });
    expect(document.activeElement).toBe(pages);
    await ctrlF(pages, view);
    const input = findInput(view.root);
    expect(document.activeElement).toBe(input);

    // The pages are the whole document tall: a plain focus() scrolls to page 1. The opener is
    // in the pages, so focus goes back through the editor.
    const focused = vi.spyOn(view.host.editor(), 'focus');
    const plain = vi.spyOn(pages, 'focus');
    await escape(input, view);
    expect(nav(view.root).getAttribute('data-open')).toBe('false');
    expect(focused).toHaveBeenCalled();
    for (const call of plain.mock.calls) expect(call[0]?.preventScroll).toBe(true);
  });
});

describe('narrow viewports', () => {
  test('the threshold leaves a readable page column beside the pane', () => {
    const reservation = navigationPaneReservation();
    expect(navigationPaneOverlays(390, reservation)).toBe(true);
    expect(
      navigationPaneOverlays(reservation + NAVIGATION_PANE_MIN_PAGE_ROOM - 1, reservation)
    ).toBe(true);
    expect(navigationPaneOverlays(reservation + NAVIGATION_PANE_MIN_PAGE_ROOM, reservation)).toBe(
      false
    );
  });

  test('at 390px the pane overlays the page, shifts nothing, and closes on a pick', async () => {
    scrollerWidth = 390;
    const view = await mountPane({ defaultOpen: true });
    const pane = nav(view.root);
    expect(pane.classList.contains('docx-nav--overlay')).toBe(true);
    expect(scrollerOf(view.root).style.getPropertyValue('--docx-nav-shift')).toBe('0px');
    await click(q(view.root, '.docx-nav__heading'), view);
    expect(pane.getAttribute('data-open')).toBe('false');
  });

  test('the review rail counts: room the rail takes is not room beside the pane', async () => {
    scrollerWidth = 700;
    const view = await mountPane();
    // 700 less the 328px reservation leaves 372px, enough alone. A 300px rail leaves too little.
    scrollerOf(view.root).style.setProperty('padding-inline-end', '300px');
    await click(q(view.root, '.docx-nav__toggle'), view);
    expect(nav(view.root).classList.contains('docx-nav--overlay')).toBe(true);
  });

  test('without a rail the same viewport docks the pane', async () => {
    scrollerWidth = 700;
    const view = await mountPane({ defaultOpen: true });
    expect(nav(view.root).classList.contains('docx-nav--overlay')).toBe(false);
  });

  test('an overlaying pane makes the page area inert until it closes', async () => {
    scrollerWidth = 390;
    const view = await mountPane({ defaultOpen: true });
    const pages = q(view.root, '.docx-pages');
    expect(pages.closest('[inert]')).not.toBeNull();
    expect(q(view.root, '.docx-nav__panel-shell').closest('[inert]')).toBeNull();
    await click(q(view.root, '.docx-nav__heading'), view);
    expect(nav(view.root).getAttribute('data-open')).toBe('false');
    expect(pages.closest('[inert]')).toBeNull();
  });

  test('a docked pane leaves the page area interactive', async () => {
    const view = await mountPane({ defaultOpen: true });
    expect(q(view.root, '.docx-pages').closest('[inert]')).toBeNull();
  });

  test('a host that keeps the pane open after a pick keeps the page inert and focus in the pane', async () => {
    scrollerWidth = 390;
    const onOpenChange = vi.fn();
    const view = await mountPane({ open: true, onOpenChange });
    const pages = q(view.root, '.docx-pages');
    const first = q(view.root, '.docx-nav__heading');
    first.focus();
    await click(first, view);
    expect(onOpenChange).toHaveBeenCalledWith(false);
    expect(nav(view.root).getAttribute('data-open')).toBe('true');
    expect(pages.closest('[inert]')).not.toBeNull();
    expect(pages.contains(document.activeElement)).toBe(false);
  });

  test('a press on the page it leaves visible closes the overlaying pane', async () => {
    scrollerWidth = 390;
    const view = await mountPane({ defaultOpen: true });
    scrollerOf(view.root).dispatchEvent(new Event('pointerdown', { bubbles: true }));
    await settle(view.fixture);
    expect(nav(view.root).getAttribute('data-open')).toBe('false');
    expect(q(view.root, '.docx-pages').closest('[inert]')).toBeNull();
  });

  test('a wide viewport keeps the pane open after a pick', async () => {
    const view = await mountPane({ defaultOpen: true });
    const pane = nav(view.root);
    expect(pane.classList.contains('docx-nav--overlay')).toBe(false);
    await click(q(view.root, '.docx-nav__heading'), view);
    expect(pane.getAttribute('data-open')).toBe('true');
  });
});

describe('language', () => {
  test('falls back to the translate given to the root', async () => {
    const translate = (key: string) =>
      key === 'navigation.openAriaLabel' ? 'Navigation öffnen' : key;
    const view = await mountPane({ translate });
    expect(q(view.root, '.docx-nav__toggle').getAttribute('aria-label')).toBe('Navigation öffnen');
    // Keys that the root resolver does not answer come from the catalog.
    expect(q(view.root, '#docx-nav-tab-find').textContent).toBe('Find');
  });

  test('the pane’s own t still wins', async () => {
    const view = await mountPane({ t: (key) => `pane:${key}`, translate: () => 'root' });
    expect(q(view.root, '.docx-nav__toggle').getAttribute('aria-label')).toBe(
      'pane:navigation.openAriaLabel'
    );
  });
});

describe('page width', () => {
  test('the shift clears the widest page, not only the caret section', async () => {
    // 1300px: the portrait page alone leaves a 242px gutter (shift 172), but the landscape page
    // widens the stack to 1056px, and the pane needs the full 328px reservation.
    scrollerWidth = 1300;
    const view = await mountPane({ defaultOpen: true, source: MIXED });
    await settle(view.fixture);
    expect(scrollerOf(view.root).style.getPropertyValue('--docx-nav-shift')).toBe(
      `${navigationPaneReservation()}px`
    );
  });
});

describe('an open toolbar popup and Ctrl/Cmd+F', () => {
  test('moving focus into the find field closes the dropdown, so Escape reaches the pane', async () => {
    const view = await mountPane({ toolbar: true });
    const scroller = scrollerOf(view.root);
    scroller.focus();
    const trigger = q(view.root, '[data-slot="alignment"] [aria-haspopup]');
    trigger.dispatchEvent(new MouseEvent('mousedown', { bubbles: true, cancelable: true }));
    await click(trigger, view);
    expect(trigger.getAttribute('aria-expanded')).toBe('true');
    await ctrlF(scroller, view);
    const input = findInput(view.root);
    expect(document.activeElement).toBe(input);
    expect(trigger.getAttribute('aria-expanded')).toBe('false');
    await escape(input, view);
    expect(nav(view.root).getAttribute('data-open')).toBe('false');
    expect(document.activeElement).toBe(scroller);
  });
});

describe('focus when the pane covers the page', () => {
  test('focus in content that turns inert moves into the pane', () => {
    const viewport = document.createElement('div');
    const pane = document.createElement('nav');
    const find = document.createElement('input');
    find.className = 'docx-nav__search-input';
    // The headings panel with no headings yet: its filter field is the entry.
    const panel = document.createElement('div');
    panel.id = 'docx-nav-panel-headings';
    panel.append(find);
    pane.append(panel);
    const rail = document.createElement('div');
    const draft = document.createElement('textarea');
    rail.append(draft);
    viewport.append(pane, rail);
    document.body.append(viewport);
    draft.focus();
    expect(document.activeElement).toBe(draft);
    const release = inertBehindPane(pane, viewport);
    expect(rail.hasAttribute('inert')).toBe(true);
    expect(document.activeElement).toBe(find);
    release();
    expect(rail.hasAttribute('inert')).toBe(false);
  });

  test('focus outside the covered content stays where it is', () => {
    const viewport = document.createElement('div');
    const pane = document.createElement('nav');
    pane.append(document.createElement('input'));
    viewport.append(pane, document.createElement('div'));
    const host = document.createElement('input');
    document.body.append(viewport, host);
    host.focus();
    const release = inertBehindPane(pane, viewport);
    expect(document.activeElement).toBe(host);
    release();
  });
});

describe('the focus target when the pane covers the page', () => {
  function paneFixture(tab: 'headings' | 'find') {
    const viewport = document.createElement('div');
    const pane = document.createElement('nav');
    for (const value of ['headings', 'find']) {
      const button = document.createElement('button');
      button.setAttribute('role', 'tab');
      button.id = `docx-nav-tab-${value}`;
      button.setAttribute('aria-selected', String(value === tab));
      pane.append(button);
    }
    const headings = document.createElement('div');
    headings.id = 'docx-nav-panel-headings';
    headings.hidden = tab !== 'headings';
    const first = document.createElement('button');
    first.className = 'docx-nav__heading';
    const current = document.createElement('button');
    current.className = 'docx-nav__heading docx-nav__heading--current';
    headings.append(first, current);
    const find = document.createElement('div');
    find.id = 'docx-nav-panel-find';
    find.hidden = tab !== 'find';
    const input = document.createElement('input');
    input.className = 'docx-nav__search-input';
    find.append(input);
    pane.append(headings, find);
    const rail = document.createElement('div');
    const draft = document.createElement('textarea');
    rail.append(draft);
    viewport.append(pane, rail);
    document.body.append(viewport);
    return { viewport, pane, current, input, draft };
  }

  test('with the Find tab active, focus goes to the query, not a hidden heading', () => {
    const view = paneFixture('find');
    view.draft.focus();
    const release = inertBehindPane(view.pane, view.viewport);
    expect(document.activeElement).toBe(view.input);
    release();
  });

  test('with the Headings tab active, focus goes to the current heading', () => {
    const view = paneFixture('headings');
    view.draft.focus();
    const release = inertBehindPane(view.pane, view.viewport);
    expect(document.activeElement).toBe(view.current);
    release();
  });
});
