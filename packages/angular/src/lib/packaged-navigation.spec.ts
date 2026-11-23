// Task 7.3: the `navigation` input of <docx-editor>, with the packaged-editor claim of
// packages/vue/test/navigation-pane-host.test.ts, the navigation claims of sugar-host.test.ts,
// and the navigation claim of live-props.test.ts.
import { ChangeDetectionStrategy, Component, signal, viewChild } from '@angular/core';
import type { ComponentFixture } from '@angular/core/testing';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { scrollerOf } from '../testing/context-menu';
import { docx } from '../testing/docx';
import { configureZoneless, render, settle } from '../testing/harness';
import { DocxEditorComponent, type DocxEditorNavigationOptions } from './docx-editor.component';

const SOURCE = docx('<w:p><w:r><w:t>alpha beta</w:t></w:r></w:p>');

@Component({
  selector: 'packaged-navigation-host',
  imports: [DocxEditorComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor [document]="bytes" [chrome]="chrome()" [navigation]="navigation()" />`,
})
class HostComponent {
  readonly bytes = SOURCE;
  readonly chrome = signal(true);
  readonly navigation = signal<boolean | DocxEditorNavigationOptions>(true);
  readonly editor = viewChild.required(DocxEditorComponent);
}

@Component({
  selector: 'packaged-navigation-attribute-host',
  imports: [DocxEditorComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor [document]="bytes" navigation="false" />`,
})
class AttributeHostComponent {
  readonly bytes = SOURCE;
}

async function mount<T>(component: new () => T, setup: (host: T) => void = () => {}) {
  const fixture: ComponentFixture<T> = await render(component);
  const root: HTMLElement = fixture.nativeElement;
  document.body.append(root);
  setup(fixture.componentInstance);
  await settle(fixture);
  return { fixture, root, host: fixture.componentInstance };
}

const nav = (root: Element) => root.querySelector<HTMLElement>('.docx-nav');

async function keydown(
  target: Element,
  fixture: ComponentFixture<unknown>,
  init: KeyboardEventInit
): Promise<KeyboardEvent> {
  const event = new KeyboardEvent('keydown', { bubbles: true, cancelable: true, ...init });
  target.dispatchEvent(event);
  await settle(fixture);
  return event;
}

const ctrlF = (target: Element, fixture: ComponentFixture<unknown>) =>
  keydown(target, fixture, { key: 'f', ctrlKey: true });

beforeEach(() => configureZoneless());
afterEach(() => document.body.replaceChildren());

describe('<docx-editor> navigation input', () => {
  test('by default, Ctrl+F opens Find from the pages and from the toolbar', async () => {
    const { fixture, root } = await mount(HostComponent);
    const pane = nav(root)!;
    expect(pane).not.toBeNull();
    expect(pane.closest('docx-editor-viewport')).not.toBeNull();
    expect(pane.getAttribute('data-open')).toBe('false');

    const event = await ctrlF(scrollerOf(root), fixture);
    expect(event.defaultPrevented).toBe(true);
    expect(pane.getAttribute('data-open')).toBe('true');
    expect(root.querySelector('#docx-nav-tab-find')!.getAttribute('aria-selected')).toBe('true');

    const input = root.querySelector('#docx-nav-panel-find .docx-nav__search-input')!;
    await keydown(input, fixture, { key: 'Escape' });
    expect(pane.getAttribute('data-open')).toBe('false');

    const toolbarButton = root.querySelector('[data-testid="docx-toolbar"] button')!;
    expect(toolbarButton).not.toBeNull();
    await ctrlF(toolbarButton, fixture);
    expect(pane.getAttribute('data-open')).toBe('true');
  });

  test('an object forwards the pane options and outputs', async () => {
    const seen: boolean[] = [];
    const { root } = await mount(HostComponent, (host) =>
      host.navigation.set({ open: false, tab: 'find', onOpenChange: (next) => seen.push(next) })
    );
    const pane = nav(root)!;
    expect(pane.getAttribute('data-open')).toBe('false');
    expect(root.querySelector('#docx-nav-tab-find')!.getAttribute('aria-selected')).toBe('true');
    root.querySelector<HTMLButtonElement>('.docx-nav__toggle')!.click();
    expect(seen).toEqual([true]);
    expect(pane.getAttribute('data-open')).toBe('false');
  });

  test('findShortcut false leaves Ctrl+F to the browser', async () => {
    const { fixture, root } = await mount(HostComponent, (host) =>
      host.navigation.set({ findShortcut: false })
    );
    expect((await ctrlF(scrollerOf(root), fixture)).defaultPrevented).toBe(false);
    expect(nav(root)!.getAttribute('data-open')).toBe('false');
  });

  test('false removes the pane, and a live change adds it again', async () => {
    const { fixture, root } = await mount(HostComponent, (host) => host.navigation.set(false));
    expect(nav(root)).toBeNull();
    expect((await ctrlF(scrollerOf(root), fixture)).defaultPrevented).toBe(false);

    fixture.componentInstance.navigation.set(true);
    await settle(fixture);
    expect(nav(root)).not.toBeNull();
    fixture.componentInstance.navigation.set(false);
    await settle(fixture);
    expect(nav(root)).toBeNull();
  });

  test('a string attribute "false" removes the pane', async () => {
    const { root } = await mount(AttributeHostComponent);
    expect(nav(root)).toBeNull();
  });

  test('the pane shows only with chrome', async () => {
    const { root } = await mount(HostComponent, (host) => host.chrome.set(false));
    expect(nav(root)).toBeNull();
  });
});
