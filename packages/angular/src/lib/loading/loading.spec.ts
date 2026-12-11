// Task 9.5a: the loading parts and the font notice: the loading indicator, the continued
// loading, and the loading and font notice claims of the chrome composition.
import { ChangeDetectionStrategy, Component, signal, viewChild, type Type } from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import type { EditorModule } from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test, vi } from 'vitest';
import { docx, largeDocx, paragraph, slicedDocx } from '../../testing/docx';
import { configureZoneless, engineOf, settle, typeText } from '../../testing/harness';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorComponent } from '../docx-editor.component';
import { DocxEditorRootDirective } from '../root.directive';
import { DocxEditorViewportComponent } from '../viewport.component';
import { DocxEditorFontNoticeComponent } from './font-notice.component';
import {
  DocxEditorLoadingComponent,
  DocxLoadingIndicatorDirective,
  DocxLoadingScreenDirective,
} from './loading.component';

const LOADING = '.docx-editor__loading';
const SMALL = docx(paragraph('hello world'));
/** Bounds an open that never ends. */
const SLICED_OPEN_TEST_TIMEOUT_MS = 45_000;

/**
 * Resolves when the engine reports that the opening document laid out its last page, and
 * rejects with the open's code on any other outcome.
 */
function openSettled(): { module: EditorModule; settled: Promise<void> } {
  let resolve!: () => void;
  let reject!: (error: Error) => void;
  const settled = new Promise<void>((done, fail) => {
    resolve = done;
    reject = fail;
  });
  return {
    module: {
      id: 'test-open-settled',
      onDiagnostic: (event) => {
        if (event.kind !== 'document.open') return;
        if (event.outcome === 'opened') resolve();
        else reject(new Error(`the open was rejected: ${event.code}`));
      },
    },
    settled,
  };
}

async function mount<T>(type: Type<T>): Promise<{
  fixture: ComponentFixture<T>;
  container: HTMLElement;
}> {
  const fixture = TestBed.createComponent(type);
  const container = fixture.nativeElement as HTMLElement;
  document.body.append(container);
  await settle(fixture);
  return { fixture, container };
}

/** Settle until `done` holds, or fail after the deadline. */
async function settleUntil(
  fixture: ComponentFixture<unknown>,
  done: () => boolean,
  timeoutMs = 20_000
): Promise<void> {
  const deadline = Date.now() + timeoutMs;
  while (!done()) {
    if (Date.now() > deadline) throw new Error('the condition did not hold in time');
    await settle(fixture, 1);
  }
}

@Component({
  selector: 'spec-loading-indicator',
  imports: [DocxEditorRootDirective, DocxEditorLoadingComponent, DocxLoadingIndicatorDirective],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot>
    <docx-editor-loading when>
      <ng-template docxLoadingIndicator><span class="mine"></span></ng-template>
    </docx-editor-loading>
  </ng-container>`,
})
class IndicatorHost {}

@Component({
  selector: 'spec-loading-screen',
  imports: [DocxEditorRootDirective, DocxEditorLoadingComponent, DocxLoadingScreenDirective],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot>
    <docx-editor-loading when>
      <ng-template docxLoadingScreen><div data-testid="host-loading">wait</div></ng-template>
    </docx-editor-loading>
  </ng-container>`,
})
class ScreenHost {}

@Component({
  selector: 'spec-loading-packaged',
  imports: [DocxEditorComponent, DocxLoadingIndicatorDirective],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor [document]="bytes" [modules]="modules" [chrome]="chrome">
    <ng-template docxLoadingIndicator>
      <span class="mine" [attr.data-place]="place(mine)" #mine>Opening document</span>
    </ng-template>
  </docx-editor>`,
})
class PackagedHost {
  bytes: Uint8Array = slicedDocx();
  modules: readonly EditorModule[] = [];
  chrome = true;
  readonly places: string[] = [];
  /** Records where each render of the indicator landed. */
  place(element: HTMLElement): string {
    const where = element.closest('.docx-opening-indicator') ? 'below the pages' : 'screen';
    if (this.places.at(-1) !== where) this.places.push(where);
    return where;
  }
}

@Component({
  selector: 'spec-loading-continued',
  imports: [
    DocxEditorRootDirective,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    DocxEditorLoadingComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="source()">
    <div style="position: relative">
      <docx-editor-loading [overlay]="overlay" />
      @if (withContent) {
        <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
      }
    </div>
  </ng-container>`,
})
class ContinuedHost {
  readonly source = signal<Uint8Array | undefined>(undefined);
  overlay = true;
  withContent = true;
}

@Component({
  selector: 'spec-font-notice',
  imports: [
    DocxEditorRootDirective,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
    DocxEditorFontNoticeComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes">
    <docx-editor-font-notice className="host-notice" />
    <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
  </ng-container>`,
})
class FontNoticeHost {
  readonly bytes = SMALL;
  readonly root = viewChild.required(DocxEditorRootDirective);
}

describe('the loading indicator template', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('docxLoadingIndicator replaces only the spinner and keeps the packaged page', async () => {
    const { fixture, container } = await mount(IndicatorHost);
    expect(container.querySelector('.docx-editor__loading-page-status .mine')).not.toBeNull();
    expect(container.querySelector('.docx-editor__loading-spinner')).toBeNull();
    fixture.destroy();
  });

  test('docxLoadingScreen replaces the whole packaged screen', async () => {
    const { fixture, container } = await mount(ScreenHost);
    expect(container.querySelector('[data-testid="host-loading"]')).not.toBeNull();
    expect(container.querySelector('.docx-editor__loading-page')).toBeNull();
    fixture.destroy();
  });

  test(
    'the packaged indicator shows on the loading page, then below the laid-out pages',
    async () => {
      const open = openSettled();
      const fixture = TestBed.createComponent(PackagedHost);
      fixture.componentInstance.modules = [open.module];
      const container = fixture.nativeElement as HTMLElement;
      document.body.append(container);
      await fixture.whenStable();
      expect(container.querySelector('.docx-editor__loading-page .mine')).not.toBeNull();
      expect(container.querySelector('.docx-editor__loading-spinner')).toBeNull();
      const host = fixture.componentInstance;
      await settleUntil(fixture, () => host.places.includes('below the pages'));
      await open.settled;
      await settle(fixture, 2);
      expect(host.places[0]).toBe('screen');
      expect(container.querySelector('.mine')).toBeNull();
      expect(container.querySelector('.docx-opening-indicator')).toBeNull();
      expect(container.querySelector(LOADING)).toBeNull();
      fixture.destroy();
    },
    SLICED_OPEN_TEST_TIMEOUT_MS
  );

  test('a file that cannot be opened ends the wait at once, with the open code', async () => {
    const open = openSettled();
    const fixture = TestBed.createComponent(PackagedHost);
    fixture.componentInstance.modules = [open.module];
    fixture.componentInstance.bytes = new TextEncoder().encode('not a docx package');
    const started = performance.now();
    document.body.append(fixture.nativeElement as HTMLElement);
    await fixture.whenStable();
    await expect(open.settled).rejects.toThrow(/the open was rejected: open\./);
    expect(performance.now() - started).toBeLessThan(5_000);
    fixture.destroy();
  });

  test('docxLoadingIndicator without chrome warns once in development', async () => {
    const warn = vi.spyOn(console, 'warn').mockImplementation(() => {});
    try {
      for (let index = 0; index < 2; index += 1) {
        const fixture = TestBed.createComponent(PackagedHost);
        fixture.componentInstance.chrome = false;
        fixture.componentInstance.bytes = SMALL;
        await fixture.whenStable();
        fixture.destroy();
      }
      const messages = warn.mock.calls.map(([message]) => String(message));
      expect(messages.filter((message) => message.includes('docxLoadingIndicator'))).toHaveLength(
        1
      );
    } finally {
      warn.mockRestore();
    }
  });
});

@Component({
  selector: 'spec-loading-sugar',
  imports: [DocxEditorComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor [document]="bytes" />`,
})
class SugarHost {
  bytes: Uint8Array | undefined = undefined;
}

@Component({
  selector: 'spec-loading-overlay',
  imports: [DocxEditorLoadingComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor-loading when overlay />`,
})
class OverlayHost {}

describe('the packaged loading page', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('mounts the default loading page while no document is available', async () => {
    const { fixture, container } = await mount(SugarHost);
    const loading = container.querySelector('.docx-editor__loading--overlay');
    expect(loading).not.toBeNull();
    expect(loading?.querySelectorAll('.docx-editor__loading-page')).toHaveLength(1);
    const toolbar = container.querySelector<HTMLFieldSetElement>('[data-testid="docx-toolbar"]');
    expect(toolbar?.disabled).toBe(true);
    fixture.destroy();
  });

  test('keeps the default loading page up while a large document opens', async () => {
    const fixture = TestBed.createComponent(SugarHost);
    fixture.componentInstance.bytes = largeDocx();
    const container = fixture.nativeElement as HTMLElement;
    document.body.append(container);
    await fixture.whenStable();
    expect(container.querySelector('.docx-editor__loading-page')).not.toBeNull();
    await settleUntil(fixture, () => container.querySelector(LOADING) === null);
    await settle(fixture, 1);
    expect(container.textContent).toContain('large body');
    const toolbar = container.querySelector<HTMLFieldSetElement>('[data-testid="docx-toolbar"]');
    expect(toolbar?.disabled).toBe(false);
    fixture.destroy();
  });

  test('overlay mode mounts outside a root, with the spinner and its label', async () => {
    const { fixture, container } = await mount(OverlayHost);
    expect(container.querySelector(LOADING)).not.toBeNull();
    expect(container.querySelectorAll('.docx-editor__loading-page')).toHaveLength(1);
    expect(container.querySelector('.docx-editor__loading-spinner')).not.toBeNull();
    expect(container.querySelector('.docx-editor-sr-only')?.textContent).toBe('Loading');
    fixture.destroy();
  });
});

describe('the loading screen while a document arrives', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  async function arrive(
    overlay: boolean,
    withContent: boolean
  ): Promise<{ fixture: ComponentFixture<ContinuedHost>; container: HTMLElement }> {
    const fixture = TestBed.createComponent(ContinuedHost);
    fixture.componentInstance.overlay = overlay;
    fixture.componentInstance.withContent = withContent;
    const container = fixture.nativeElement as HTMLElement;
    document.body.append(container);
    await settle(fixture);
    return { fixture, container };
  }

  // A new element would replay the overlay's appearance delay, and the workspace would show.
  test('the overlay stays the same element when a LARGE document arrives', async () => {
    const { fixture, container } = await arrive(true, true);
    const overlay = container.querySelector(LOADING);
    expect(overlay).not.toBeNull();
    const removed: Node[] = [];
    const observer = new MutationObserver((records) => {
      for (const record of records) removed.push(...record.removedNodes);
    });
    observer.observe(container, { childList: true, subtree: true });

    fixture.componentInstance.source.set(largeDocx());
    await settle(fixture, 1);
    expect(container.querySelector(LOADING)).toBe(overlay);
    await settleUntil(fixture, () => container.querySelector(LOADING) === null);
    await Promise.resolve();
    observer.disconnect();
    // Removed once, when the pages arrive, and never replaced on the way.
    expect(removed.filter((node) => node === overlay)).toHaveLength(1);
    fixture.destroy();
  });

  test('the in-flow screen also stays the same element, so its spinner keeps turning', async () => {
    const { fixture, container } = await arrive(false, true);
    const screen = container.querySelector(LOADING);
    expect(screen).not.toBeNull();
    fixture.componentInstance.source.set(largeDocx());
    await settle(fixture, 1);
    expect(container.querySelector(LOADING)).toBe(screen);
    await settleUntil(fixture, () => container.querySelector(LOADING) === null);
    fixture.destroy();
  });

  test('a SMALL document arriving under the overlay still removes it', async () => {
    const { fixture, container } = await arrive(true, true);
    expect(container.querySelector(LOADING)).not.toBeNull();
    fixture.componentInstance.source.set(SMALL);
    await settle(fixture);
    expect(container.querySelector(LOADING)).toBeNull();
    fixture.destroy();
  });

  test('an engine that is never attached does not keep the overlay up', async () => {
    const { fixture, container } = await arrive(true, false);
    expect(container.querySelector(LOADING)).not.toBeNull();
    fixture.componentInstance.source.set(largeDocx());
    await settleUntil(fixture, () => container.querySelector(LOADING) === null);
    fixture.destroy();
  });
});

describe('the font notice', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('stays hidden without substitutions', async () => {
    const { fixture, container } = await mount(FontNoticeHost);
    expect(container.querySelector('.docx-font-notice')).toBeNull();
    fixture.destroy();
  });

  test('lists the substituted fonts, and Dismiss hides it until the set changes', async () => {
    const { fixture, container } = await mount(FontNoticeHost);
    const editor = engineOf(fixture.componentInstance.root().context.editor());
    let substitutions = ['Contoso Sans', 'Fabrikam Serif'];
    const snapshot = editor.snapshot.bind(editor);
    vi.spyOn(editor, 'snapshot').mockImplementation((options) => ({
      ...snapshot(options),
      fontSubstitutions: substitutions,
    }));
    typeText(editor, 'a');
    await settle(fixture);
    const notice = container.querySelector<HTMLElement>('.docx-font-notice.host-notice');
    expect(notice?.getAttribute('role')).toBe('status');
    expect(notice?.querySelector('.docx-font-notice__text')?.textContent).toContain(
      'Contoso Sans, Fabrikam Serif'
    );
    notice?.querySelector<HTMLButtonElement>('.docx-font-notice__dismiss')?.click();
    await settle(fixture, 1);
    expect(container.querySelector('.docx-font-notice')).toBeNull();

    substitutions = ['Contoso Sans'];
    typeText(editor, 'b');
    await settle(fixture);
    expect(container.querySelector('.docx-font-notice')?.textContent).toContain('Contoso Sans');
    fixture.destroy();
  });

  test('the packaged editor renders it below the chrome band and the ruler row', async () => {
    @Component({
      selector: 'spec-font-notice-packaged',
      imports: [DocxEditorComponent],
      changeDetection: ChangeDetectionStrategy.OnPush,
      template: `<docx-editor [document]="bytes" />`,
    })
    class Host {
      readonly bytes = SMALL;
      readonly editor = viewChild.required(DocxEditorComponent);
    }
    const { fixture, container } = await mount(Host);
    const editor = engineOf(fixture.componentInstance.editor().getEditor());
    const snapshot = editor.snapshot.bind(editor);
    vi.spyOn(editor, 'snapshot').mockImplementation((options) => ({
      ...snapshot(options),
      fontSubstitutions: ['Contoso Sans'],
    }));
    // The rulers start hidden.
    editor.exec({ type: 'toggleRulers' });
    typeText(editor, 'a');
    await settle(fixture);
    const band = container.querySelector('[data-testid="docx-editor-chrome-band"]');
    const notice = container.querySelector('.docx-font-notice');
    expect(notice).not.toBeNull();
    const rulerRow = band?.nextElementSibling;
    expect(rulerRow?.getAttribute('data-testid')).toBe('docx-editor-ruler-row');
    expect(rulerRow?.nextElementSibling?.contains(notice!)).toBe(true);
    fixture.destroy();
  });
});
