// Task 6.6: the claims of packages/vue/test/equation-popup.test.ts.
import { ChangeDetectionStrategy, Component, Directive, signal, viewChild } from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test, vi } from 'vitest';
import * as publicApi from '../../public-api';
import { docx } from '../../testing/docx';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorComponent, type DocxEditorMode } from '../docx-editor.component';
import { provideDocxEditorPopups } from '../popups/popup-config';
import { DocxEditorRootDirective } from '../root.directive';
import { DocxEditorViewportComponent } from '../viewport.component';
import { DocxEditorEquationComponent } from './equation.component';

const M = 'http://schemas.openxmlformats.org/officeDocument/2006/math';
const SOURCE = docx(
  `<w:p><m:oMath xmlns:m="${M}"><m:sSup><m:e><m:r><m:t>x</m:t></m:r></m:e>` +
    '<m:sup><m:r><m:t>2</m:t></m:r></m:sup></m:sSup></m:oMath></w:p>'
);
const REPLACEMENT_SOURCE = docx(
  `<w:p><m:oMath xmlns:m="${M}"><m:r><m:t>y</m:t></m:r></m:oMath></w:p>`
);
// Without m:chr the n-ary operator is an integral, which compact text cannot spell.
const INTEGRAL_SOURCE = docx(
  `<w:p><m:oMath xmlns:m="${M}"><m:nary><m:naryPr/><m:sub><m:r><m:t>a</m:t></m:r></m:sub>` +
    '<m:sup><m:r><m:t>b</m:t></m:r></m:sup><m:e><m:r><m:t>y</m:t></m:r></m:e></m:nary></m:oMath></w:p>'
);

@Directive()
abstract class Host {
  readonly bytes = signal<Uint8Array>(SOURCE);
  readonly mode = signal<DocxEditorMode>('edit');
  readonly shown = signal(true);
  abstract editor(): DocxEditorInstance;
}

@Component({
  selector: 'spec-equation-composed',
  imports: [
    DocxEditorRootDirective,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    DocxEditorEquationComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes()" [mode]="mode()">
    <docx-editor-viewport>
      <docx-editor-content />
      @if (shown()) {
        <docx-editor-equation />
      }
    </docx-editor-viewport>
  </ng-container>`,
})
class ComposedHostComponent extends Host {
  readonly root = viewChild.required(DocxEditorRootDirective);
  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

@Component({
  selector: 'spec-equation-packaged',
  imports: [DocxEditorComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor [document]="bytes()" [chrome]="false" />`,
})
class PackagedHostComponent extends Host {
  readonly packaged = viewChild.required(DocxEditorComponent);
  editor(): DocxEditorInstance {
    return engineOf(this.packaged().getEditor());
  }
}

interface Mounted {
  fixture: ComponentFixture<Host>;
  root: HTMLElement;
  editor: () => DocxEditorInstance;
  update: (action?: () => unknown) => Promise<void>;
}

async function mount(
  options: { mode?: DocxEditorMode; bytes?: Uint8Array; packaged?: boolean } = {}
): Promise<Mounted> {
  const fixture: ComponentFixture<Host> = TestBed.createComponent<Host>(
    options.packaged ? PackagedHostComponent : ComposedHostComponent
  );
  if (options.mode) fixture.componentInstance.mode.set(options.mode);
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

const popup = (view: Mounted) => view.root.querySelector('[data-testid="equation-popup"]');
const field = (view: Mounted) =>
  view.root.querySelector<HTMLInputElement>('[data-testid="equation-popup-input"]')!;
const button = (view: Mounted, testId: string) =>
  view.root.querySelector<HTMLButtonElement>(`[data-testid="${testId}"]`)!;

async function open(view: Mounted): Promise<void> {
  const equation = view.root.querySelector('[data-docx-equation]');
  if (!equation) throw new Error('no painted equation');
  await view.update(() =>
    equation.dispatchEvent(new MouseEvent('click', { bubbles: true, cancelable: true }))
  );
}

async function input(view: Mounted, value: string): Promise<void> {
  const element = field(view);
  element.value = value;
  await view.update(() => element.dispatchEvent(new InputEvent('input', { bubbles: true })));
}

async function click(view: Mounted, testId: string): Promise<void> {
  await view.update(() =>
    button(view, testId).dispatchEvent(new MouseEvent('click', { bubbles: true, cancelable: true }))
  );
}

// jsdom has no PointerEvent, so the specs press with a MouseEvent of type `pointerdown`.

/** Count the calls to `editor.focus`: jsdom cannot focus the editable pages. */
function watchFocus(view: Mounted): () => number {
  const spy = vi.spyOn(view.editor(), 'focus');
  return () => spy.mock.calls.length;
}

beforeEach(() => configureZoneless());

afterEach(() => {
  vi.restoreAllMocks();
  document.body.replaceChildren();
});

describe('the default Angular equation popup', () => {
  test('is available from the public API', () => {
    expect(publicApi.DocxEditorEquationComponent).toBe(DocxEditorEquationComponent);
  });

  test('mounts from the packaged editor', async () => {
    const view = await mount({ packaged: true });
    await open(view);
    expect(popup(view)).not.toBeNull();
    view.fixture.destroy();
  });

  test('the packaged editor leaves a provided equation entry in place', async () => {
    TestBed.configureTestingModule({ providers: [provideDocxEditorPopups({ equation: false })] });
    const view = await mount({ packaged: true });
    await open(view);
    expect(popup(view)).toBeNull();
    view.fixture.destroy();
  });

  test('seeds the linear form and applies to the retained equation id', async () => {
    const view = await mount();
    const focusCalls = watchFocus(view);
    await open(view);

    expect(field(view).value).toBe('x^{2}');
    expect(view.editor().surface!.retainedSelection()).not.toBeNull();
    const equationId = view.editor().surface!.equations.equationAtCaret()!.id;

    await input(view, '{a+b}/{2}');
    expect(field(view).value).toBe('{a+b}/{2}');
    const mousedown = new MouseEvent('mousedown', { bubbles: true, cancelable: true });
    expect(button(view, 'equation-popup-apply').dispatchEvent(mousedown)).toBe(false);
    await click(view, 'equation-popup-apply');

    expect(popup(view)).toBeNull();
    expect(view.editor().surface!.retainedSelection()).toBeNull();
    expect(view.editor().surface!.equations.equationById(equationId)?.linear).toBe('{a+b}/{2}');
    expect(focusCalls()).toBe(1);
    view.fixture.destroy();
  });

  test('describes apply errors and restores focus on Escape', async () => {
    const view = await mount();
    const focusCalls = watchFocus(view);
    await open(view);

    expect(field(view).getAttribute('aria-describedby')).toBeNull();
    await input(view, 'x^');
    await click(view, 'equation-popup-apply');
    const alert = view.root.querySelector<HTMLElement>('[role="alert"]')!;
    expect(alert.textContent).toContain('could not be applied');
    expect(field(view).getAttribute('aria-describedby')).toContain(alert.id);

    await view.update(() =>
      document.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }))
    );
    expect(popup(view)).toBeNull();
    expect(focusCalls()).toBe(1);
    view.fixture.destroy();
  });

  test('closes outside without restoring focus and deletes with focus restoration', async () => {
    const view = await mount();
    const focusCalls = watchFocus(view);
    await open(view);
    const outside = document.createElement('button');
    document.body.append(outside);
    outside.focus();
    await view.update(() =>
      outside.dispatchEvent(
        new MouseEvent('pointerdown', { bubbles: true, cancelable: true, button: 0 })
      )
    );
    expect(popup(view)).toBeNull();
    expect(document.activeElement).toBe(outside);
    expect(focusCalls()).toBe(0);

    await open(view);
    await click(view, 'equation-popup-delete');
    expect(view.root.querySelector('[data-docx-equation]')).toBeNull();
    expect(popup(view)).toBeNull();
    expect(focusCalls()).toBe(1);
    view.fixture.destroy();
  });

  test('closes when the same editor loads a replacement document', async () => {
    const view = await mount();
    await open(view);
    await input(view, 'stale');

    await view.update(() => view.editor().load(REPLACEMENT_SOURCE));

    expect(popup(view)).toBeNull();
    expect(view.editor().surface!.equations.equationAtCaret()?.linear).toBe('y');
    view.fixture.destroy();
  });

  test('closes when an external edit removes the active equation', async () => {
    const view = await mount();
    await open(view);
    const equationId = view.editor().surface!.equations.equationAtCaret()!.id;

    await view.update(() =>
      expect(view.editor().surface!.equations.removeEquation(equationId)).toBe(true)
    );

    expect(popup(view)).toBeNull();
    view.fixture.destroy();
  });

  test('disables mutations with the localized viewing reason', async () => {
    const view = await mount({ mode: 'view' });
    await open(view);

    expect(button(view, 'equation-popup-apply').disabled).toBe(true);
    expect(button(view, 'equation-popup-delete').disabled).toBe(true);
    expect(
      view.root.querySelector('[data-testid="equation-popup-disabled-reason"]')?.textContent
    ).toContain('open for viewing');
    view.fixture.destroy();
  });

  test('explains why an equation without a linear form cannot be replaced', async () => {
    const view = await mount({ bytes: INTEGRAL_SOURCE });
    await open(view);

    expect(button(view, 'equation-popup-apply').disabled).toBe(true);
    expect(button(view, 'equation-popup-delete').disabled).toBe(false);
    expect(
      view.root.querySelector('[data-testid="equation-popup-disabled-reason"]')?.textContent?.trim()
    ).toBe('This equation has no linear form, so it cannot be replaced from text');
    view.fixture.destroy();
  });

  test('does not apply Enter while an input method is composing', async () => {
    const view = await mount();
    await open(view);
    const equationId = view.editor().surface!.equations.equationAtCaret()!.id;
    await input(view, 'y');

    await view.update(() =>
      field(view).dispatchEvent(
        new KeyboardEvent('keydown', { key: 'Enter', bubbles: true, isComposing: true })
      )
    );

    expect(popup(view)).not.toBeNull();
    expect(view.editor().surface!.equations.equationById(equationId)?.linear).toBe('x^{2}');
    view.fixture.destroy();
  });

  test('removes document listeners when the popup unmounts', async () => {
    const view = await mount();
    const added: Array<[string, unknown]> = [];
    const removed: Array<[string, unknown]> = [];
    const add = vi.spyOn(document, 'addEventListener');
    const remove = vi.spyOn(document, 'removeEventListener');
    await open(view);
    for (const [type, listener] of add.mock.calls) {
      if (type === 'keydown' || type === 'pointerdown') added.push([type, listener]);
    }
    await view.update(() => view.fixture.componentInstance.shown.set(false));
    for (const [type, listener] of remove.mock.calls) {
      if (type === 'keydown' || type === 'pointerdown') removed.push([type, listener]);
    }

    expect(popup(view)).toBeNull();
    expect(added.length).toBeGreaterThan(0);
    for (const [type, listener] of added) {
      expect(removed.filter(([t, l]) => t === type && l === listener)).toHaveLength(1);
    }
    view.fixture.destroy();
  });
});
