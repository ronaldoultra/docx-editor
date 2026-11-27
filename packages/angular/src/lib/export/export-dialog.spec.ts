// Task 6.5: the export popup claims. File > Export, its packaged
// dialog, and the `export` entry of the popup registry.
import { ChangeDetectionStrategy, Component, input, signal } from '@angular/core';
import { TestBed } from '@angular/core/testing';
import type { ChromeExportFormat, ChromeExportHandlers } from '@docx-editor.dev/core/editor';
import { afterEach, describe, expect, test } from 'vitest';
import { docx, paragraph } from '../../testing/docx';
import { configureZoneless, render, settle } from '../../testing/harness';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorComponent } from '../docx-editor.component';
import { DocxEditorMenuComponent } from '../menu/menu-bar.component';
import { provideDocxEditorPopups, type DocxEditorPopups } from '../popups/popup-config';
import { DocxEditorRootDirective } from '../root.directive';
import { DocxEditorViewportComponent } from '../viewport.component';
import { DocxEditorExportDialogComponent } from './export-dialog.component';

const SOURCE = docx(paragraph('hello world'));
// Specs pass a `pdf` handler: the built-in converter loads pdfkit, which jsdom does not need.
const failingPdf = async (): Promise<never> => {
  throw new Error('PDF service unavailable');
};

let popups: DocxEditorPopups = {};
let exporters: ChromeExportHandlers | undefined;

@Component({
  selector: 'spec-export-parts-host',
  imports: [
    DocxEditorRootDirective,
    DocxEditorMenuComponent,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes" [popups]="popups">
    <div docxEditorMenu [overflow]="false" [exporters]="exporters"></div>
    <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
  </ng-container>`,
})
class PartsHostComponent {
  readonly bytes = SOURCE;
  readonly popups = popups;
  readonly exporters = exporters;
}

@Component({
  selector: 'spec-export-packaged-host',
  imports: [DocxEditorComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor [document]="bytes" [menu]="{ exporters, overflow: false }" />`,
})
class PackagedHostComponent {
  readonly bytes = SOURCE;
  readonly exporters = exporters;
}

let latest: CustomExportComponent | null = null;

/** A registry popup that keeps its own count, to show that its state lives on. */
@Component({
  selector: 'spec-custom-export',
  imports: [DocxEditorExportDialogComponent],
  template: `<docx-editor-export-dialog
    className="custom-export"
    [styles]="{ 'max-width': '420px' }"
    [preset]="false"
    [open]="open()"
    [format]="format()"
    [pending]="pending()"
    [error]="error()"
    [closeHandler]="closeHandler()"
  >
    <p>{{ error() || format() }}</p>
    <button type="button" data-count (click)="count.set(count() + 1)">Count {{ count() }}</button>
    <button type="button" data-dismiss (click)="closeHandler()?.()">Dismiss export</button>
  </docx-editor-export-dialog>`,
})
class CustomExportComponent {
  readonly open = input(false);
  readonly format = input<ChromeExportFormat>('markdown');
  readonly pending = input(false);
  readonly error = input('');
  readonly closeHandler = input<() => void>();
  readonly count = signal(0);

  constructor() {
    latest = this;
  }
}

async function mount(
  packaged: boolean,
  entries: DocxEditorPopups,
  handlers?: ChromeExportHandlers
): Promise<HTMLElement> {
  popups = entries;
  exporters = handlers;
  configureZoneless(packaged ? [provideDocxEditorPopups(entries)] : []);
  const fixture = await render<object>(packaged ? PackagedHostComponent : PartsHostComponent);
  const root: HTMLElement = fixture.nativeElement;
  document.body.append(root);
  await settle(fixture);
  return root;
}

async function exportPdf(root: HTMLElement): Promise<void> {
  root.querySelector<HTMLButtonElement>('[data-menu="file"] .docx-menubar__trigger')!.click();
  await settle(undefined, 2);
  root.querySelector('.docx-menubar__submenu')!.dispatchEvent(new MouseEvent('mouseenter'));
  await settle(undefined, 2);
  root.querySelector<HTMLButtonElement>('[data-slot="file.exportPdf"]')!.click();
  await settle(undefined, 3);
}

afterEach(() => {
  TestBed.resetTestingModule();
  document.body.replaceChildren();
  latest = null;
});

for (const packaged of [false, true]) {
  describe(`File > Export (packaged=${packaged})`, () => {
    test('an export override keeps its component state from progress to failure', async () => {
      let fail!: (reason: Error) => void;
      const conversion = new Promise<never>((_resolve, reject) => {
        fail = reject;
      });
      const root = await mount(
        packaged,
        { export: CustomExportComponent },
        { pdf: () => conversion }
      );
      await exportPdf(root);
      expect(latest?.open()).toBe(true);
      expect(latest?.format()).toBe('pdf');
      expect(latest?.pending()).toBe(true);
      expect(latest?.error()).toBe('');
      expect(root.querySelectorAll('dialog')).toHaveLength(1);
      expect(root.querySelector('.custom-export')?.getAttribute('style')).toContain('420px');
      root.querySelector<HTMLButtonElement>('[data-count]')!.click();
      await settle(undefined, 2);

      fail(new Error('PDF service unavailable'));
      await settle(undefined, 3);
      expect(latest?.pending()).toBe(false);
      expect(latest?.error()).toContain('PDF service unavailable');
      expect(root.querySelector('[data-count]')?.textContent).toBe('Count 1');

      root.querySelector<HTMLButtonElement>('[data-dismiss]')!.click();
      await settle(undefined, 2);
      expect(root.querySelector('dialog')).toBeNull();
      // A new export renders a new instance, so the count starts again.
      await exportPdf(root);
      expect(root.querySelector('[data-count]')?.textContent).toBe('Count 0');
    });

    test('a registry entry with static inputs shows a conversion error', async () => {
      const root = await mount(
        packaged,
        {
          export: {
            component: DocxEditorExportDialogComponent,
            inputs: { className: 'own-export' },
          },
        },
        { pdf: failingPdf }
      );
      await exportPdf(root);
      expect(root.querySelector('[role="alert"]')?.textContent).toContain(
        'PDF service unavailable'
      );
      expect(root.querySelector('[role="alertdialog"]')?.classList.contains('own-export')).toBe(
        true
      );
      root.querySelector<HTMLButtonElement>('dialog button')!.click();
      await settle(undefined, 2);
      expect(root.querySelector('[role="alertdialog"]')).toBeNull();
    });

    test('false hides the feedback and keeps the conversion', async () => {
      let calls = 0;
      const root = await mount(
        packaged,
        { export: false },
        {
          pdf: async () => {
            calls++;
            throw new Error('Handled by the host');
          },
        }
      );
      await exportPdf(root);
      expect(calls).toBe(1);
      expect(root.querySelector('dialog')).toBeNull();
      await exportPdf(root);
      expect(calls).toBe(2);
    });
  });
}

describe('the packaged export dialog', () => {
  test('File > Export shows a failed conversion in the packaged dialog', async () => {
    const root = await mount(false, {}, { pdf: failingPdf });
    await exportPdf(root);
    const dialog = root.querySelector('dialog')!;
    expect(dialog.getAttribute('data-docx-dialog')).toBe('export');
    expect(dialog.getAttribute('aria-label')).toBe('PDF export failed');
    expect(root.querySelector('[role="alert"]')?.textContent).toContain('PDF service unavailable');
    root.querySelector<HTMLButtonElement>('dialog button')!.click();
    await settle(undefined, 2);
    expect(root.querySelector('dialog')).toBeNull();
  });

  test('the dialog follows its open input', async () => {
    @Component({
      selector: 'spec-export-direct-host',
      imports: [DocxEditorExportDialogComponent],
      template: `<docx-editor-export-dialog [open]="open()" [pending]="true" format="markdown" />`,
    })
    class DirectHostComponent {
      readonly open = signal(false);
    }
    configureZoneless();
    const fixture = await render(DirectHostComponent);
    const root: HTMLElement = fixture.nativeElement;
    expect(root.querySelector('dialog')).toBeNull();
    fixture.componentInstance.open.set(true);
    await settle(fixture);
    expect(root.querySelector('dialog')?.getAttribute('aria-label')).toBe('Exporting Markdown…');
    expect(root.querySelector('[role="status"]')).not.toBeNull();
  });
});
