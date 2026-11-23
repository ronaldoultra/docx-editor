// Task 6.5: the claims of packages/vue/test/print-popup.test.ts. File › Print, its packaged
// dialog, Ctrl+P, and the `print` entry of the popup registry.
import { ChangeDetectionStrategy, Component, input, signal } from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import type { ChromeExportHandlers } from '@docx-editor.dev/core/editor';
import { afterAll, afterEach, beforeAll, describe, expect, test, vi } from 'vitest';
import { docx, paragraph } from '../../testing/docx';
import { configureZoneless, render, settle } from '../../testing/harness';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorComponent } from '../docx-editor.component';
import { DocxEditorMenuComponent } from '../menu/menu-bar.component';
import { provideDocxEditorPopups, type DocxEditorPopups } from '../popups/popup-config';
import { DocxEditorRootDirective } from '../root.directive';
import { DocxEditorViewportComponent } from '../viewport.component';
import { DocxEditorPrintDialogComponent } from './print-dialog.component';

const SOURCE = docx(paragraph('hello world'));
// Built with this realm's Uint8Array: the engine checks the PDF bytes with `instanceof`.
const PDF = Uint8Array.from('%PDF-1.7\n', (character) => character.charCodeAt(0));
const PDF_MISSING =
  'Install @docx-editor.dev/docx-to-pdf on your Node.js server and configure menu.exporters.pdf.';

let popups: DocxEditorPopups = {};
let exporters: ChromeExportHandlers | undefined;
let printSettings: boolean | undefined;

@Component({
  selector: 'spec-print-parts-host',
  imports: [
    DocxEditorRootDirective,
    DocxEditorMenuComponent,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes" [popups]="popups">
    <div
      docxEditorMenu
      [overflow]="false"
      [exporters]="exporters"
      [printSettings]="printSettings"
    ></div>
    <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
  </ng-container>`,
})
class PartsHostComponent {
  readonly bytes = SOURCE;
  readonly popups = popups;
  readonly exporters = exporters;
  readonly printSettings = printSettings;
}

@Component({
  selector: 'spec-print-packaged-host',
  imports: [DocxEditorComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor [document]="bytes" [menu]="{ exporters, overflow: false }" />`,
})
class PackagedHostComponent {
  readonly bytes = SOURCE;
  readonly exporters = exporters;
}

let latest: CustomPrintComponent | null = null;

/** A registry popup that keeps its own count, to show that its state lives on. */
@Component({
  selector: 'spec-custom-print',
  imports: [DocxEditorPrintDialogComponent],
  template: `<docx-editor-print-dialog
    className="custom-print"
    [styles]="{ 'max-width': '420px' }"
    [preset]="false"
    [open]="open()"
    [pending]="pending()"
    [error]="error()"
    [url]="url()"
    [closeHandler]="closeHandler()"
  >
    <p>{{ pending() ? 'Converting' : error() }}</p>
    <button type="button" (click)="count.set(count() + 1)">Count {{ count() }}</button>
    <button type="button" (click)="closeHandler()?.()">Done</button>
  </docx-editor-print-dialog>`,
})
class CustomPrintComponent {
  readonly open = input(false);
  readonly pending = input(false);
  readonly error = input('');
  readonly url = input('');
  readonly closeHandler = input<() => void>();
  readonly count = signal(0);

  constructor() {
    latest = this;
  }
}

interface Mounted {
  readonly fixture: ComponentFixture<object>;
  readonly root: HTMLElement;
}

async function mount(
  packaged: boolean,
  entries: DocxEditorPopups,
  handlers?: ChromeExportHandlers,
  settings?: boolean
): Promise<Mounted> {
  popups = entries;
  exporters = handlers;
  printSettings = settings;
  configureZoneless(packaged ? [provideDocxEditorPopups(entries)] : []);
  const fixture = await render<object>(packaged ? PackagedHostComponent : PartsHostComponent);
  const root: HTMLElement = fixture.nativeElement;
  document.body.append(root);
  await settle(fixture);
  return { fixture, root };
}

/** Opens the File menu and returns its Print row. */
async function printRow(root: HTMLElement): Promise<HTMLButtonElement> {
  root.querySelector<HTMLButtonElement>('[data-menu="file"] .docx-menubar__trigger')!.click();
  await settle(undefined, 2);
  return root.querySelector<HTMLButtonElement>('[data-slot="file.print"]')!;
}

/** Selects File › Print and leaves any settings step open. */
async function openPrint(root: HTMLElement): Promise<void> {
  (await printRow(root)).click();
  await settle(undefined, 3);
}

/** Selects File › Print and confirms the settings step when it shows. */
async function selectPrint(root: HTMLElement): Promise<void> {
  await openPrint(root);
  if (!root.querySelector('[data-docx-part="print-settings"]')) return;
  button(root, 'Print')!.click();
  await settle(undefined, 3);
}

/** Loads the hidden print frame with a window that records print calls. */
async function loadPrintFrame(calls: string[]): Promise<void> {
  const frame = document.querySelector<HTMLIFrameElement>('[data-docx-print-frame]')!;
  // A modal dialog would make the print frame inert, so it must be closed by now.
  const target = {
    focus: () => calls.push('focus'),
    print: () => calls.push(document.querySelector('dialog[open]') ? 'print-under-modal' : 'print'),
  };
  Object.defineProperty(frame, 'contentWindow', { configurable: true, get: () => target });
  frame.dispatchEvent(new Event('load'));
  await settle(undefined, 3);
}

function button(root: HTMLElement, name: string): HTMLButtonElement | undefined {
  return [...root.querySelectorAll<HTMLButtonElement>('dialog button')].find(
    (element) => element.textContent?.trim() === name
  );
}

function control(root: HTMLElement, type: 'radio' | 'checkbox', name: string) {
  return [...root.querySelectorAll<HTMLLabelElement>('dialog label')]
    .find((label) => label.textContent?.trim() === name)
    ?.querySelector<HTMLInputElement>(`input[type="${type}"]`);
}

function printKey(repeat = false): KeyboardEvent {
  return new KeyboardEvent('keydown', {
    key: 'p',
    code: 'KeyP',
    ctrlKey: true,
    repeat,
    bubbles: true,
    cancelable: true,
  });
}

/** Makes the browser report no PDF viewer until the returned function runs. */
function withoutPdfViewer(): () => void {
  Object.defineProperty(navigator, 'pdfViewerEnabled', { configurable: true, value: false });
  return () => delete (navigator as { pdfViewerEnabled?: boolean }).pdfViewerEnabled;
}

// jsdom has no object URLs.
const savedCreate = URL.createObjectURL;
const savedRevoke = URL.revokeObjectURL;
beforeAll(() => {
  let next = 0;
  URL.createObjectURL = () => `blob:spec/${++next}`;
  URL.revokeObjectURL = () => {};
});
afterAll(() => {
  URL.createObjectURL = savedCreate;
  URL.revokeObjectURL = savedRevoke;
});
afterEach(() => {
  TestBed.resetTestingModule();
  document.body.replaceChildren();
  latest = null;
});

for (const packaged of [false, true]) {
  describe(`File › Print (packaged=${packaged})`, () => {
    test('File › Print converts, opens the print dialog, and closes', async () => {
      let finish!: (value: { bytes: Uint8Array }) => void;
      const { root } = await mount(
        packaged,
        {},
        { pdf: () => new Promise((resolve) => (finish = resolve)) }
      );
      await selectPrint(root);
      const dialog = root.querySelector('dialog')!;
      expect(dialog.getAttribute('aria-label')).toBe('Preparing to print…');
      expect(dialog.getAttribute('data-docx-dialog')).toBe('print');
      expect(button(root, 'Cancel')).toBeDefined();

      finish({ bytes: PDF });
      await settle(undefined, 3);
      const calls: string[] = [];
      await loadPrintFrame(calls);
      expect(calls).toEqual(['focus', 'print']);
      // The browser print dialog replaces the editor popup.
      expect(root.querySelector('dialog')).toBeNull();
      // The frame stays while the browser prints from it, inside the editor.
      expect(document.querySelectorAll('[data-docx-print-frame]')).toHaveLength(1);
      expect(
        document.querySelector('[data-docx-print-frame]')?.closest('.docx-editor')
      ).not.toBeNull();

      const again = await printRow(root);
      expect(again.disabled).toBe(false);
      again.click();
      await settle(undefined, 3);
      // A new print replaces the previous frame.
      expect(document.querySelector('[data-docx-print-frame]')).toBeNull();
    });

    test('Cancel discards a conversion that finishes later', async () => {
      let finish!: (value: { bytes: Uint8Array }) => void;
      const { root } = await mount(
        packaged,
        {},
        { pdf: () => new Promise((resolve) => (finish = resolve)) }
      );
      await selectPrint(root);
      button(root, 'Cancel')!.click();
      await settle(undefined, 2);
      expect(root.querySelector('dialog')).toBeNull();
      finish({ bytes: PDF });
      await settle(undefined, 3);
      expect(root.querySelector('dialog')).toBeNull();
      expect(document.querySelector('[data-docx-print-frame]')).toBeNull();
      expect((await printRow(root)).disabled).toBe(false);
    });

    test('a missing PDF handler shows the setup instructions', async () => {
      const { root } = await mount(packaged, {});
      await selectPrint(root);
      const dialog = root.querySelector('dialog')!;
      expect(dialog.getAttribute('role')).toBe('alertdialog');
      expect(dialog.getAttribute('aria-label')).toBe('Print failed');
      expect(root.querySelector('[role="alert"]')?.textContent).toContain(PDF_MISSING);
      expect(root.querySelector('dialog a')).toBeNull();
      button(root, 'Close')!.click();
      await settle(undefined, 2);
      expect(root.querySelector('dialog')).toBeNull();
    });

    test('without a PDF viewer, the dialog offers the PDF', async () => {
      const restore = withoutPdfViewer();
      try {
        const { root } = await mount(packaged, {}, { pdf: async () => ({ bytes: PDF }) });
        await selectPrint(root);
        expect(root.querySelector('[role="alert"]')?.textContent).toContain(
          'cannot print PDF files'
        );
        const open = root.querySelector('dialog a')!;
        expect(open.textContent?.trim()).toBe('Open PDF');
        expect(open.getAttribute('href')).toMatch(/^blob:/);
        expect(open.getAttribute('rel')).toContain('noopener');
        expect(document.querySelector('[data-docx-print-frame]')).toBeNull();
        button(root, 'Close')!.click();
        await settle(undefined, 2);
        expect(root.querySelector('dialog')).toBeNull();
      } finally {
        restore();
      }
    });

    test('a print override keeps its component state from progress to failure', async () => {
      let fail!: (reason: Error) => void;
      const { root } = await mount(
        packaged,
        { print: CustomPrintComponent },
        { pdf: () => new Promise((_resolve, reject) => (fail = reject)) }
      );
      await selectPrint(root);
      expect(latest?.open()).toBe(true);
      expect(latest?.pending()).toBe(true);
      expect(latest?.error()).toBe('');
      expect(latest?.url()).toBe('');
      expect(root.querySelector('.custom-print')?.getAttribute('style')).toContain('420px');
      button(root, 'Count 0')!.click();
      await settle(undefined, 2);
      fail(new Error('PDF service unavailable'));
      await settle(undefined, 3);
      expect(latest?.pending()).toBe(false);
      expect(latest?.error()).toContain('PDF service unavailable');
      expect(button(root, 'Count 1')).toBeDefined();
      button(root, 'Done')!.click();
      await settle(undefined, 2);
      expect(root.querySelector('dialog')).toBeNull();
      await selectPrint(root);
      expect(button(root, 'Count 0')).toBeDefined();
    });

    test('false hides the feedback and still prints', async () => {
      let conversions = 0;
      const { root } = await mount(
        packaged,
        { print: false },
        {
          pdf: async () => {
            conversions++;
            return { bytes: PDF };
          },
        }
      );
      await selectPrint(root);
      expect(root.querySelector('dialog')).toBeNull();
      const calls: string[] = [];
      await loadPrintFrame(calls);
      expect(calls).toEqual(['focus', 'print']);
      const again = await printRow(root);
      expect(again.disabled).toBe(false);
      again.click();
      await settle(undefined, 3);
      expect(conversions).toBe(2);
    });

    test('File › Print asks which markup and comments print', async () => {
      const views: unknown[] = [];
      const { root } = await mount(
        packaged,
        {},
        {
          pdf: async (_bytes, printed) => {
            views.push(printed);
            return { bytes: PDF };
          },
        }
      );
      await openPrint(root);
      // Nothing converts until the user confirms.
      expect(views).toEqual([]);
      expect(root.querySelector('dialog')?.getAttribute('aria-label')).toBe('Print');
      expect(control(root, 'radio', 'No Markup')?.checked).toBe(true);
      expect(control(root, 'checkbox', 'Print comments')?.disabled).toBe(false);
      expect(control(root, 'checkbox', 'Print comments')?.checked).toBe(true);
      const note = 'Outside All Markup, comments print as notes on the commented text.';
      expect(root.textContent).toContain(note);
      expect(
        [...root.querySelectorAll('dialog input[type="radio"]')].map((radio) =>
          radio.parentElement?.textContent?.trim()
        )
      ).toEqual(['Simple Markup', 'All Markup', 'No Markup', 'Original']);

      control(root, 'radio', 'All Markup')!.click();
      await settle(undefined, 2);
      expect(root.textContent).not.toContain(note);
      control(root, 'checkbox', 'Print comments')!.click();
      await settle(undefined, 2);
      expect(control(root, 'checkbox', 'Print comments')?.checked).toBe(false);

      button(root, 'Print')!.click();
      await settle(undefined, 3);
      expect(views).toHaveLength(1);
      expect(views[0]).toMatchObject({ displayMode: 'all-markup', comments: false });
      // The progress view takes the focus from the removed Print button.
      expect(document.activeElement?.textContent?.trim()).toBe('Cancel');
    });

    test('Cancel on the settings step prints nothing', async () => {
      let conversions = 0;
      const { root } = await mount(
        packaged,
        {},
        {
          pdf: async () => {
            conversions++;
            return { bytes: PDF };
          },
        }
      );
      await openPrint(root);
      button(root, 'Cancel')!.click();
      await settle(undefined, 2);
      expect(root.querySelector('dialog')).toBeNull();
      expect(conversions).toBe(0);
      expect((await printRow(root)).disabled).toBe(false);
    });
  });
}

describe('File › Print sessions', () => {
  test('with no popup, a failed print does not lock File › Print', async () => {
    const logged = vi.spyOn(console, 'error').mockImplementation(() => {});
    let conversions = 0;
    const { root } = await mount(
      false,
      { print: false },
      {
        pdf: async () => {
          conversions++;
          throw new Error('Handled by the host');
        },
      }
    );
    await selectPrint(root);
    expect(root.querySelector('dialog')).toBeNull();
    const again = await printRow(root);
    expect(again.disabled).toBe(false);
    again.click();
    await settle(undefined, 3);
    expect(conversions).toBe(2);
    // No popup reports the failure, so the console does.
    expect(logged).toHaveBeenCalledWith('[docx-editor] print failed', expect.any(Error));
    logged.mockRestore();
  });

  test('Cancel while the PDF loads stops before the print dialog opens', async () => {
    let finish!: (value: { bytes: Uint8Array }) => void;
    const { root } = await mount(
      false,
      {},
      { pdf: () => new Promise((resolve) => (finish = resolve)) }
    );
    await selectPrint(root);
    finish({ bytes: PDF });
    await settle(undefined, 3);
    // The conversion is done and the frame loads. The progress popup still shows.
    expect(document.querySelector('[data-docx-print-frame]')).not.toBeNull();
    button(root, 'Cancel')!.click();
    await settle(undefined, 2);
    const calls: string[] = [];
    await loadPrintFrame(calls);
    expect(calls).toEqual([]);
    expect(root.querySelector('dialog')).toBeNull();
    expect((await printRow(root)).disabled).toBe(false);
  });

  test('destroying the bar during the conversion discards the PDF', async () => {
    let finish!: (value: { bytes: Uint8Array }) => void;
    const { fixture, root } = await mount(
      false,
      {},
      { pdf: () => new Promise((resolve) => (finish = resolve)) }
    );
    await selectPrint(root);
    fixture.destroy();
    root.remove();
    finish({ bytes: PDF });
    await settle(undefined, 3);
    expect(document.querySelector('[data-docx-print-frame]')).toBeNull();
  });

  test('printSettings false prints the current view without asking', async () => {
    const views: unknown[] = [];
    const { root } = await mount(
      false,
      {},
      {
        pdf: async (_bytes, printed) => {
          views.push(printed);
          return { bytes: PDF };
        },
      },
      false
    );
    await openPrint(root);
    expect(root.querySelector('dialog input[type="radio"]')).toBeNull();
    expect(views).toHaveLength(1);
    expect(views[0]).not.toHaveProperty('comments');
  });

  test('a double click on Print converts once', async () => {
    let conversions = 0;
    const { root } = await mount(
      false,
      {},
      {
        pdf: () => {
          conversions++;
          return new Promise(() => {});
        },
      }
    );
    await openPrint(root);
    const print = button(root, 'Print')!;
    print.click();
    print.click();
    await settle(undefined, 2);
    expect(conversions).toBe(1);
  });
});

describe('the print shortcut', () => {
  test('the Print row shows its shortcut only with a PDF handler', async () => {
    const configured = await mount(false, {}, { pdf: async () => ({ bytes: PDF }) });
    expect((await printRow(configured.root)).textContent).toContain('Ctrl+P');
    TestBed.resetTestingModule();
    document.body.replaceChildren();
    const unconfigured = await mount(false, {});
    expect((await printRow(unconfigured.root)).textContent).not.toContain('Ctrl+P');
  });

  test('Ctrl+P prints from the editor only with a PDF handler', async () => {
    const configured = await mount(false, {}, { pdf: () => new Promise(() => {}) });
    let event = printKey();
    configured.root.querySelector('[data-testid="docx-menubar"]')!.dispatchEvent(event);
    await settle(undefined, 3);
    expect(event.defaultPrevented).toBe(true);
    expect(configured.root.querySelector('dialog')?.getAttribute('aria-label')).toBe('Print');
    TestBed.resetTestingModule();
    document.body.replaceChildren();

    const unconfigured = await mount(false, {});
    event = printKey();
    unconfigured.root.querySelector('[data-testid="docx-menubar"]')!.dispatchEvent(event);
    await settle(undefined, 3);
    expect(event.defaultPrevented).toBe(false);
    expect(unconfigured.root.querySelector('dialog')).toBeNull();
  });

  test('the print shortcut inside the progress dialog does not print the page', async () => {
    const { root } = await mount(false, {}, { pdf: () => new Promise(() => {}) });
    await selectPrint(root);
    const event = printKey();
    button(root, 'Cancel')!.dispatchEvent(event);
    expect(event.defaultPrevented).toBe(true);
  });

  test('with no popup, a busy print leaves the shortcut to the browser', async () => {
    const { root } = await mount(false, { print: false }, { pdf: () => new Promise(() => {}) });
    await selectPrint(root);
    const event = printKey();
    root.querySelector('[data-testid="docx-menubar"]')!.dispatchEvent(event);
    expect(event.defaultPrevented).toBe(false);
  });

  test('the print shortcut on the settings step starts printing', async () => {
    let conversions = 0;
    const { root } = await mount(
      false,
      {},
      {
        pdf: () => {
          conversions++;
          return new Promise(() => {});
        },
      }
    );
    await openPrint(root);
    const event = printKey();
    control(root, 'radio', 'No Markup')!.dispatchEvent(event);
    await settle(undefined, 3);
    expect(event.defaultPrevented).toBe(true);
    expect(conversions).toBe(1);
    expect(root.querySelector('dialog')?.getAttribute('aria-label')).toBe('Preparing to print…');
  });

  test('an auto-repeated print shortcut does not confirm the settings', async () => {
    let conversions = 0;
    const { root } = await mount(
      false,
      {},
      {
        pdf: () => {
          conversions++;
          return new Promise(() => {});
        },
      }
    );
    await openPrint(root);
    const held = printKey(true);
    control(root, 'radio', 'No Markup')!.dispatchEvent(held);
    await settle(undefined, 2);
    expect(held.defaultPrevented).toBe(true);
    expect(conversions).toBe(0);
    expect(root.querySelector('dialog')?.getAttribute('aria-label')).toBe('Print');
  });
});

describe('the packaged print dialog', () => {
  @Component({
    selector: 'spec-print-direct-host',
    imports: [DocxEditorPrintDialogComponent],
    template: `<docx-editor-print-dialog
      [open]="open()"
      [pending]="false"
      error="Print failed"
      [url]="url()"
    />`,
  })
  class DirectHostComponent {
    readonly open = signal(true);
    readonly url = signal('javascript:alert(1)');
  }

  test('the dialog links only to blob URLs', async () => {
    configureZoneless();
    const fixture = await render(DirectHostComponent);
    const root: HTMLElement = fixture.nativeElement;
    expect(root.querySelector('dialog')).not.toBeNull();
    expect(root.querySelector('dialog a')).toBeNull();
    fixture.componentInstance.url.set('blob:spec/own');
    await settle(fixture);
    expect(root.querySelector('dialog a')?.getAttribute('href')).toBe('blob:spec/own');
  });

  test('the dialog follows its open input', async () => {
    configureZoneless();
    const fixture = await render(DirectHostComponent);
    fixture.componentInstance.open.set(false);
    await settle(fixture);
    expect((fixture.nativeElement as HTMLElement).querySelector('dialog')).toBeNull();
  });
});
