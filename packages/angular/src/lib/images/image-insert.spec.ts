// Task 8.1: the picture insert. Ports the claims of `image-authoring.test.ts` and
// `image-insert-refusal.test.ts`: a PNG gets the size of its physical resolution, a refused
// file shows an editor dialog and never a browser alert, and `imageInsertError` replaces it.
import { ChangeDetectionStrategy, Component, input, signal, viewChild } from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test, vi } from 'vitest';
import { docx, paragraph } from '../../testing/docx';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import { PNG_1X1, headerDecodePort } from '../../testing/picture';
import { DocxEditorContentComponent } from '../content.component';
import { DocxEditorMenuComponent } from '../menu/menu-bar.component';
import type { DocxEditorPopups } from '../popups/popup-config';
import { DocxEditorRootDirective } from '../root.directive';
import { DocxEditorToolbarComponent } from '../toolbar/toolbar.component';
import { DocxEditorViewportComponent } from '../viewport.component';
import { normalizeImageBytes } from './normalize-image';

function pngWithPhysicalSize(width: number, height: number, pixelsPerMeter: number): Uint8Array {
  const source = PNG_1X1.slice();
  const writeUint32 = (bytes: Uint8Array, offset: number, value: number): void => {
    bytes[offset] = (value >>> 24) & 0xff;
    bytes[offset + 1] = (value >>> 16) & 0xff;
    bytes[offset + 2] = (value >>> 8) & 0xff;
    bytes[offset + 3] = value & 0xff;
  };
  writeUint32(source, 16, width);
  writeUint32(source, 20, height);
  const phys = Uint8Array.from([
    0, 0, 0, 9, 0x70, 0x48, 0x59, 0x73, 0, 0, 0, 0, 0, 0, 0, 0, 1, 0, 0, 0, 0,
  ]);
  writeUint32(phys, 8, pixelsPerMeter);
  writeUint32(phys, 12, pixelsPerMeter);
  const out = new Uint8Array(source.length + phys.length);
  out.set(source.subarray(0, 33));
  out.set(phys, 33);
  out.set(source.subarray(33), 33 + phys.length);
  return out;
}

/** A registry entry that shows the message in a paragraph of its own. */
@Component({
  selector: 'spec-own-refusal',
  template: `<p data-testid="own-refusal">{{ message() }}</p>`,
})
class OwnRefusalComponent {
  readonly message = input('');
}

@Component({
  selector: 'spec-image-insert-host',
  imports: [
    DocxEditorRootDirective,
    DocxEditorToolbarComponent,
    DocxEditorMenuComponent,
    DocxEditorViewportComponent,
    DocxEditorContentComponent,
  ],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container
    docxEditorRoot
    [document]="bytes"
    [popups]="popups()"
    [imageDecodePort]="decodePort"
  >
    <div docxEditorMenu></div>
    <fieldset docxEditorToolbar></fieldset>
    <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
  </ng-container>`,
})
class InsertHostComponent {
  readonly bytes = docx(paragraph('Text'));
  // jsdom cannot decode pictures.
  readonly decodePort = headerDecodePort;
  readonly popups = signal<DocxEditorPopups | undefined>(undefined);
  readonly root = viewChild.required(DocxEditorRootDirective);

  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

async function mount(popups?: DocxEditorPopups): Promise<ComponentFixture<InsertHostComponent>> {
  const fixture = TestBed.createComponent(InsertHostComponent);
  fixture.componentInstance.popups.set(popups);
  document.body.append(fixture.nativeElement);
  await settle(fixture);
  const surface = fixture.componentInstance.editor().surface!;
  const paragraphId = surface.session.paragraphIds()[0]!;
  surface.setSelection({ anchor: { paragraphId, offset: 1 }, head: { paragraphId, offset: 1 } });
  await settle(fixture);
  return fixture;
}

const fileInput = (root: HTMLElement) =>
  root.querySelector<HTMLInputElement>('.docx-image-insert__input')!;

async function choose(root: HTMLElement, file: File): Promise<void> {
  const input = fileInput(root);
  Object.defineProperty(input, 'files', { value: [file], configurable: true });
  input.dispatchEvent(new Event('change'));
  await settle(undefined, 3);
}

const nonImage = () => new File([new TextEncoder().encode('PK not a picture')], 'report.docx');
const refusalDialog = () => document.querySelector('[data-docx-dialog="imageInsertError"]');

/** jsdom's `Blob` has no `arrayBuffer`. Browsers have it, and the insert reads with it. */
function readWithFileReader(this: Blob): Promise<ArrayBuffer> {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => resolve(reader.result as ArrayBuffer);
    reader.onerror = () => reject(reader.error);
    reader.readAsArrayBuffer(this);
  });
}

beforeEach(() => {
  configureZoneless();
  Blob.prototype.arrayBuffer ??= readWithFileReader;
  // jsdom has no modal dialogs.
  HTMLDialogElement.prototype.showModal ??= function showModal(this: HTMLDialogElement) {
    this.setAttribute('open', '');
  };
});
afterEach(() => document.body.replaceChildren());

describe('inserts validated image files', () => {
  test('uses PNG physical resolution for the inserted size', () => {
    const normalized = normalizeImageBytes(pngWithPhysicalSize(144, 72, 5669));
    expect(normalized.ok).toBe(true);
    if (!normalized.ok) return;
    expect(normalized.widthPoints).toBe(72);
    expect(normalized.heightPoints).toBe(36);
  });

  test('a chosen PNG becomes a picture at the caret, and one undo removes it', async () => {
    const fixture = await mount();
    const editor = fixture.componentInstance.editor();
    await choose(fixture.nativeElement, new File([PNG_1X1], 'dot.png', { type: 'image/png' }));
    expect(refusalDialog()).toBeNull();
    expect(editor.surface!.session.bodyText()).toContain('￼');
    editor.exec({ type: 'undo' });
    expect(editor.surface!.session.bodyText()).not.toContain('￼');
    fixture.destroy();
  });
});

describe('picture refusal', () => {
  test('a refused file shows an editor dialog, never a browser alert', async () => {
    const alert = vi.spyOn(window, 'alert').mockImplementation(() => {});
    try {
      const fixture = await mount();
      await choose(fixture.nativeElement, nonImage());
      expect(alert).not.toHaveBeenCalled();
      const dialog = refusalDialog()!;
      expect(dialog.getAttribute('role')).toBe('alertdialog');
      expect(dialog.textContent).toContain('The file is not a supported PNG, JPEG, or GIF image.');
      const close = [...dialog.querySelectorAll('button')].find(
        (button) => button.textContent?.trim() === 'Close'
      )!;
      close.click();
      await settle(fixture, 2);
      expect(refusalDialog()).toBeNull();
      fixture.destroy();
    } finally {
      alert.mockRestore();
    }
  });

  test('an unreadable file shows a refusal without an unhandled rejection', async () => {
    const fixture = await mount();
    const editor = fixture.componentInstance.editor();
    const before = editor.getDocumentHandle().revision;
    const file = new File([], 'unreadable.png', { type: 'image/png' });
    file.arrayBuffer = async () => {
      throw new Error('read failed');
    };
    await choose(fixture.nativeElement, file);
    expect(refusalDialog()).not.toBeNull();
    expect(editor.getDocumentHandle().revision).toBe(before);
    fixture.destroy();
  });

  test('imageInsertError replaces the refusal dialog, and false shows nothing', async () => {
    const custom = await mount({ imageInsertError: OwnRefusalComponent });
    await choose(custom.nativeElement, nonImage());
    expect(document.querySelector('[data-testid="own-refusal"]')?.textContent).toContain(
      'PNG, JPEG, or GIF'
    );
    expect(refusalDialog()).toBeNull();
    custom.destroy();
    document.body.replaceChildren();

    const silent = await mount({ imageInsertError: false });
    await choose(silent.nativeElement, nonImage());
    expect(refusalDialog()).toBeNull();
    silent.destroy();
  });
});

describe('the picture insert controls', () => {
  test('Insert > Image opens the file picker, and the bar has no insert button without a picture', async () => {
    const fixture = await mount();
    const root: HTMLElement = fixture.nativeElement;
    const click = vi.spyOn(fileInput(root), 'click').mockImplementation(() => {});
    // Without a selected picture, inserting lives in the Insert menu, not in the bar.
    expect(root.querySelector('fieldset [data-slot="image.insert"]')).toBeNull();
    root.querySelector<HTMLButtonElement>('[data-menu="insert"] .docx-menubar__trigger')!.click();
    await settle(fixture, 2);
    const row = root.querySelector<HTMLButtonElement>(
      '[data-menu="insert"] [data-slot="image.insert"]'
    )!;
    expect(row).not.toBeNull();
    expect(row.disabled).toBe(false);
    row.click();
    await settle(fixture, 2);
    expect(click).toHaveBeenCalledTimes(1);
    fixture.destroy();
  });
});
