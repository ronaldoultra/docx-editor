// Task 9.1: the claims of packages/vue/test/header-footer-chrome.test.ts.
import { ChangeDetectionStrategy, Component, viewChild, type Type } from '@angular/core';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test, vi } from 'vitest';
import * as publicApi from '../../public-api';
import { headerDocx } from '../../testing/docx';
import { configureZoneless, engineOf, render, settle } from '../../testing/harness';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorComponent } from '../docx-editor.component';
import { DocxEditorRootDirective } from '../root.directive';
import { DocxEditorViewportComponent } from '../viewport.component';
import { DocxEditorHeaderFooterChromeComponent } from './header-footer-chrome.component';

const SOURCE = headerDocx();

interface EditorHost {
  editor(): DocxEditorInstance;
}

@Component({
  selector: 'spec-hf-chrome-composed',
  imports: [
    DocxEditorRootDirective,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    DocxEditorHeaderFooterChromeComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes" mode="edit">
    <docx-editor-viewport>
      <docx-editor-header-footer-chrome className="spec-bar" />
      <docx-editor-content />
    </docx-editor-viewport>
  </ng-container>`,
})
class ComposedHostComponent implements EditorHost {
  readonly bytes = SOURCE;
  readonly root = viewChild.required(DocxEditorRootDirective);
  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

@Component({
  selector: 'spec-hf-chrome-packaged',
  imports: [DocxEditorComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor [document]="bytes" />`,
})
class PackagedHostComponent implements EditorHost {
  readonly bytes = SOURCE;
  readonly packaged = viewChild.required(DocxEditorComponent);
  editor(): DocxEditorInstance {
    return engineOf(this.packaged().getEditor());
  }
}

@Component({
  selector: 'spec-hf-chrome-bare',
  imports: [DocxEditorComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor [document]="bytes" [chrome]="false" />`,
})
class BareHostComponent extends PackagedHostComponent {}

async function mount(component: Type<EditorHost>) {
  const fixture = await render(component);
  const container: HTMLElement = fixture.nativeElement;
  document.body.append(container);
  await settle(fixture);
  const editor = () => fixture.componentInstance.editor();
  return {
    container,
    editor,
    bar: () => container.querySelector<HTMLElement>('[data-testid="docx-hf-chrome"]'),
    menu: () => container.querySelector('.docx-hf-chrome__options-menu'),
    options: () =>
      [...container.querySelectorAll('button')].find((button) =>
        button.textContent?.includes('Options')
      ) as HTMLButtonElement,
    item: (text: string) =>
      [...container.querySelectorAll<HTMLButtonElement>('button[role="menuitem"]')].find((button) =>
        button.textContent?.includes(text)
      ),
    openHeader: async () => {
      expect(editor().exec({ type: 'editHeaderFooter', position: 'header' }).ok).toBe(true);
      await settle(fixture);
    },
    settle: () => settle(fixture),
  };
}

/** Press the pages the way the surface does: it cancels and stops `pointerdown`. jsdom has no `PointerEvent`. */
function pressCancelledPages(container: HTMLElement): MouseEvent {
  const target = container.ownerDocument.createElement('span');
  container.querySelector('.docx-pages')!.append(target);
  target.addEventListener('pointerdown', (event) => {
    event.preventDefault();
    event.stopPropagation();
  });
  const event = new MouseEvent('pointerdown', { bubbles: true, cancelable: true });
  target.dispatchEvent(event);
  target.remove();
  return event;
}

beforeEach(() => configureZoneless());
afterEach(() => document.body.replaceChildren());

describe('<docx-editor-header-footer-chrome>', () => {
  test('is public', () => {
    expect(publicApi.DocxEditorHeaderFooterChromeComponent).toBe(
      DocxEditorHeaderFooterChromeComponent
    );
    expect(typeof publicApi.injectHeaderFooterState).toBe('function');
  });

  test('is hidden until a furniture scope opens', async () => {
    const view = await mount(ComposedHostComponent);
    expect(view.bar()).toBeNull();
  });

  test('shows the active region after editHeaderFooter', async () => {
    const view = await mount(ComposedHostComponent);
    await view.openHeader();
    const bar = view.bar()!;
    expect(bar).toBeTruthy();
    expect(bar.classList).toContain('docx-context-bar');
    expect(bar.classList).toContain('spec-bar');
    expect(bar.style.visibility).toBe('visible');
    expect(bar.style.left).toMatch(/px$/);
    expect(bar.style.top).toMatch(/px$/);
    expect(bar.style.width).toMatch(/px$/);
    expect(bar.textContent).toContain('Header');
  });

  test('leaving the scope hides the bar and closes its menu', async () => {
    const view = await mount(ComposedHostComponent);
    await view.openHeader();
    view.options().click();
    await view.settle();
    expect(view.menu()).not.toBeNull();
    view.item('Close')!.click();
    await view.settle();
    expect(view.editor().getHeaderFooterState()?.editing ?? null).toBeNull();
    expect(view.bar()).toBeNull();
  });

  test('Options opens the header menu with page field actions', async () => {
    const view = await mount(ComposedHostComponent);
    await view.openHeader();
    const trigger = view.options();
    expect(trigger.getAttribute('aria-expanded')).toBe('false');
    trigger.click();
    await view.settle();
    expect(trigger.getAttribute('aria-expanded')).toBe('true');
    expect(view.item('Insert current page number')?.disabled).toBe(false);
    expect(view.item('Remove header')).toBeTruthy();
  });

  test('a page field runs its command and closes the menu', async () => {
    const view = await mount(ComposedHostComponent);
    await view.openHeader();
    view.options().click();
    await view.settle();
    const exec = vi.spyOn(view.editor(), 'exec');
    view.item('Insert current page number')!.click();
    await view.settle();
    expect(exec).toHaveBeenCalledWith({ type: 'insertPageField', field: 'PAGE' });
    expect(exec.mock.results[0]?.value).toMatchObject({ ok: true });
    expect(view.menu()).toBeNull();
  });

  test('a press on the pages closes the options menu, although the pages cancel it', async () => {
    const view = await mount(ComposedHostComponent);
    await view.openHeader();
    view.options().click();
    await view.settle();
    expect(view.menu()).not.toBeNull();
    view.menu()!.dispatchEvent(new MouseEvent('pointerdown', { bubbles: true }));
    await view.settle();
    expect(view.menu()).not.toBeNull();
    const event = pressCancelledPages(view.container);
    await view.settle();
    expect(event.defaultPrevented).toBe(true);
    expect(view.menu()).toBeNull();
  });
});

describe('the packaged <docx-editor>', () => {
  test('shows the bar with its chrome', async () => {
    const view = await mount(PackagedHostComponent);
    expect(view.bar()).toBeNull();
    await view.openHeader();
    expect(view.bar()?.textContent).toContain('Header');
  });

  test('shows no bar without chrome', async () => {
    const view = await mount(BareHostComponent);
    await view.openHeader();
    expect(view.bar()).toBeNull();
  });
});
