// Task 8.1: the picture parts of the toolbar and the selection overlay. Ports the claims of
// `image-panel-rows.test.ts` (in the "⋯" panel, each part is a whole labeled row that opens its
// popup) and `image-overlay-history.test.ts` (the focused overlay forwards undo and redo).
import { ChangeDetectionStrategy, Component, Directive, signal, viewChild } from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { configureZoneless, engineOf, settle } from '../../testing/harness';
import { headerDecodePort, inlinePictureDocx, selectPicture } from '../../testing/picture';
import {
  measure,
  panelOf,
  restoreResizeObserver,
  toolbarOf,
  useMockResizeObserver,
} from '../../testing/toolbar';
import { DocxEditorContentComponent } from '../content.component';
import type { DocxEditorPopups } from '../popups/popup-config';
import { DocxEditorRootDirective } from '../root.directive';
import { DOCX_TOOLBAR_PLACEMENT } from '../toolbar/toolbar-context';
import { DocxEditorToolbarComponent } from '../toolbar/toolbar.component';
import { DocxEditorViewportComponent } from '../viewport.component';
import {
  DocxToolbarImageInsertComponent,
  DocxToolbarImagePropertiesComponent,
} from './toolbar-image-buttons.component';
import { DocxToolbarImageAltTextComponent } from './toolbar-image-alt-text.component';
import { DocxToolbarImageWrapComponent } from './toolbar-image-wrap.component';

/** The parts below render as "⋯" panel rows. */
@Directive({
  selector: '[specPanelRows]',
  providers: [{ provide: DOCX_TOOLBAR_PLACEMENT, useValue: 'panel' }],
})
class PanelRowsDirective {}

@Directive()
abstract class Host {
  readonly bytes = inlinePictureDocx();
  // jsdom cannot decode pictures.
  readonly decodePort = headerDecodePort;
  readonly popups = signal<DocxEditorPopups | undefined>(undefined);
  readonly root = viewChild.required(DocxEditorRootDirective);

  editor(): DocxEditorInstance {
    return engineOf(this.root().context.editor());
  }
}

const IMPORTS = [
  DocxEditorRootDirective,
  DocxEditorViewportComponent,
  DocxEditorContentComponent,
  DocxToolbarImageInsertComponent,
  DocxToolbarImagePropertiesComponent,
  DocxToolbarImageWrapComponent,
  DocxToolbarImageAltTextComponent,
];

@Component({
  selector: 'spec-image-panel-rows',
  imports: [...IMPORTS, PanelRowsDirective],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes" [imageDecodePort]="decodePort">
    <div specPanelRows>
      <button docxToolbarImageInsert></button>
      <button docxToolbarImageProperties></button>
      <div docxToolbarImageWrap></div>
      <div docxToolbarImageAltText></div>
    </div>
    <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
  </ng-container>`,
})
class PanelRowsHostComponent extends Host {}

@Component({
  selector: 'spec-image-bar-parts',
  imports: IMPORTS,
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container docxEditorRoot [document]="bytes" [imageDecodePort]="decodePort">
    <div docxToolbarImageWrap></div>
    <div docxToolbarImageAltText></div>
    <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
  </ng-container>`,
})
class BarPartsHostComponent extends Host {}

@Component({
  selector: 'spec-image-toolbar',
  imports: [...IMPORTS, DocxEditorToolbarComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<ng-container
    docxEditorRoot
    [document]="bytes"
    [imageDecodePort]="decodePort"
    [popups]="popups()"
  >
    <fieldset docxEditorToolbar></fieldset>
    <docx-editor-viewport><docx-editor-content /></docx-editor-viewport>
  </ng-container>`,
})
class ToolbarHostComponent extends Host {}

async function mount<T extends Host>(
  type: new () => T,
  popups?: DocxEditorPopups
): Promise<{ fixture: ComponentFixture<T>; root: HTMLElement; editor: DocxEditorInstance }> {
  const fixture = TestBed.createComponent(type);
  fixture.componentInstance.popups.set(popups);
  document.body.append(fixture.nativeElement);
  await settle(fixture);
  const editor = fixture.componentInstance.editor();
  await selectPicture(editor);
  await settle(fixture, 2);
  return { fixture, root: fixture.nativeElement, editor };
}

const button = (root: Element, slot: string) =>
  root.querySelector<HTMLButtonElement>(`button[data-slot="${slot}"]`)!;

beforeEach(() => {
  configureZoneless();
  // jsdom has no modal dialogs.
  HTMLDialogElement.prototype.showModal ??= function showModal(this: HTMLDialogElement) {
    this.setAttribute('open', '');
  };
});
afterEach(() => {
  restoreResizeObserver();
  document.body.replaceChildren();
});

describe('picture parts in the "⋯" panel', () => {
  test('each part is a full-width labeled row, and a click opens its popup', async () => {
    const { fixture, root } = await mount(PanelRowsHostComponent);
    for (const slot of ['image.insert', 'image.properties', 'image.wrap', 'image.altText']) {
      const row = button(root, slot);
      expect(row).not.toBeNull();
      expect(row.classList.contains('docx-toolbar__more-command')).toBe(true);
      expect(row.classList.contains('docx-toolbar__button')).toBe(false);
      expect(row.querySelector('.docx-toolbar__more-command-label')?.textContent).toBeTruthy();
    }
    // An insert is not offered while a picture is selected; the other three are.
    expect(button(root, 'image.insert').disabled).toBe(true);

    button(root, 'image.wrap').click();
    await settle(fixture, 2);
    expect(root.querySelector('[role="menu"]')).not.toBeNull();

    button(root, 'image.altText').click();
    await settle(fixture, 2);
    expect(button(root, 'image.altText').getAttribute('aria-expanded')).toBe('true');

    button(root, 'image.properties').click();
    await settle(fixture, 2);
    expect(
      document.querySelector('[role="dialog"][data-docx-dialog="imageProperties"]')
    ).not.toBeNull();
    fixture.destroy();
  });

  test('in the bar, the same parts stay icon buttons', async () => {
    const { fixture, root } = await mount(BarPartsHostComponent);
    for (const slot of ['image.wrap', 'image.altText']) {
      const trigger = button(root, slot);
      expect(trigger.classList.contains('docx-toolbar__button')).toBe(true);
      expect(trigger.querySelector('.docx-toolbar__more-command-label')).toBeNull();
    }
    fixture.destroy();
  });

  test('a selected picture collapsed into More shows clickable rows', async () => {
    useMockResizeObserver();
    const { fixture, root } = await mount(ToolbarHostComponent);
    const toolbar = toolbarOf(root);
    // Each group is wider than the bar, so all collapse into More.
    await measure(toolbar, 200, 150);
    toolbar.querySelector<HTMLButtonElement>('[aria-label="More"]')!.click();
    await settle(fixture, 2);
    const panel = panelOf(root)!;
    expect(panel).not.toBeNull();
    for (const slot of ['image.properties', 'image.wrap', 'image.altText']) {
      const row = panel.querySelector<HTMLButtonElement>(`button[data-slot="${slot}"]`);
      expect(row).not.toBeNull();
      expect(row!.disabled).toBe(false);
      expect(row!.classList.contains('docx-toolbar__more-command')).toBe(true);
      // Not a plain-text label beside a small icon button.
      expect(row!.closest('.docx-toolbar__more-control')).toBeNull();
    }
    panel.querySelector<HTMLButtonElement>('button[data-slot="image.wrap"]')!.click();
    await settle(fixture, 2);
    expect(panel.querySelector('[role="menu"]')).not.toBeNull();
    // Opening the wrap menu keeps More open, so the choice can be made.
    expect(panelOf(root)).not.toBeNull();
    fixture.destroy();
  });
});

describe('the picture controls change the picture through the engine', () => {
  test('a wrap choice and an alt text apply in one undo step each', async () => {
    const { fixture, root, editor } = await mount(BarPartsHostComponent);
    expect(editor.getSelectedImage()!.wrap).toBe('inline');
    button(root, 'image.wrap').click();
    await settle(fixture, 2);
    const square = [...root.querySelectorAll<HTMLButtonElement>('[role="menuitemradio"]')].find(
      (item) => item.textContent?.trim() === 'Square'
    )!;
    square.click();
    await settle(fixture, 2);
    expect(root.querySelector('[role="menu"]')).toBeNull();
    await selectPicture(editor);
    expect(editor.getSelectedImage()!.wrap).toBe('square');

    button(root, 'image.altText').click();
    await settle(fixture, 2);
    const area = root.querySelector<HTMLTextAreaElement>('.docx-toolbar__alt-text-panel textarea')!;
    expect(area.value).toBe('Green square');
    area.value = 'A small green box';
    area.dispatchEvent(new Event('input'));
    const apply = [
      ...root.querySelectorAll<HTMLButtonElement>('.docx-toolbar__alt-text-panel button'),
    ].find((item) => item.textContent?.trim() === 'Apply')!;
    apply.click();
    await settle(fixture, 2);
    expect(root.querySelector('.docx-toolbar__alt-text-panel')).toBeNull();
    await selectPicture(editor);
    expect(editor.getSelectedImage()!.description).toBe('A small green box');
    editor.exec({ type: 'undo' });
    await selectPicture(editor);
    expect(editor.getSelectedImage()!.description).toBe('Green square');
    fixture.destroy();
  });

  test('the properties dialog applies a new size in one command', async () => {
    const { fixture, root, editor } = await mount(ToolbarHostComponent);
    const before = editor.getSelectedImage()!.widthEmu;
    button(root, 'image.properties').click();
    await settle(fixture, 2);
    const dialog = document.querySelector('[data-docx-dialog="imageProperties"]')!;
    const width = dialog.querySelector<HTMLInputElement>('[data-docx-part="width"]')!;
    const height = dialog.querySelector<HTMLInputElement>('[data-docx-part="height"]')!;
    expect(width.value).toBe('72');
    width.value = '144';
    width.dispatchEvent(new Event('change'));
    await settle(fixture, 1);
    // The aspect stays as it was only when it is locked; this picture is not locked.
    expect(height.value).toBe('72');
    dialog.querySelector<HTMLButtonElement>('[data-docx-part="apply"]')!.click();
    await settle(fixture, 2);
    expect(document.querySelector('[data-docx-dialog="imageProperties"]')).toBeNull();
    await selectPicture(editor);
    expect(editor.getSelectedImage()!.widthEmu).toBe(before * 2);
    editor.exec({ type: 'undo' });
    await selectPicture(editor);
    expect(editor.getSelectedImage()!.widthEmu).toBe(before);
    fixture.destroy();
  });

  test('an imageProperties entry of false opens nothing', async () => {
    const { fixture, root } = await mount(ToolbarHostComponent, { imageProperties: false });
    button(root, 'image.properties').click();
    await settle(fixture, 2);
    expect(document.querySelector('[data-docx-dialog="imageProperties"]')).toBeNull();
    fixture.destroy();
  });
});

describe('the picture selection overlay', () => {
  function overlayKey(root: HTMLElement, init: KeyboardEventInit): KeyboardEvent {
    const overlay = root.querySelector<HTMLElement>('.docx-image-selection-overlay');
    if (!overlay) throw new Error('overlay missing');
    const event = new KeyboardEvent('keydown', { bubbles: true, cancelable: true, ...init });
    overlay.dispatchEvent(event);
    return event;
  }

  test('Mod+Z on the overlay undoes a resize, and Mod+Shift+Z redoes it', async () => {
    const { fixture, root, editor } = await mount(BarPartsHostComponent);
    const beforeWidth = editor.getSelectedImage()!.widthEmu;
    overlayKey(root, { key: 'ArrowRight', altKey: true });
    await selectPicture(editor);
    const resizedWidth = editor.getSelectedImage()!.widthEmu;
    expect(resizedWidth).toBeGreaterThan(beforeWidth);

    const undo = overlayKey(root, { key: 'z', metaKey: true });
    // Handled here, so the browser does not run its own undo on the focused control.
    expect(undo.defaultPrevented).toBe(true);
    await selectPicture(editor);
    expect(editor.getSelectedImage()!.widthEmu).toBe(beforeWidth);

    overlayKey(root, { key: 'Z', ctrlKey: true, shiftKey: true });
    await selectPicture(editor);
    expect(editor.getSelectedImage()!.widthEmu).toBe(resizedWidth);
    fixture.destroy();
  });

  test('the overlay names the picture and has eight resize handles', async () => {
    const { fixture, root, editor } = await mount(BarPartsHostComponent);
    const overlay = root.querySelector<HTMLElement>('.docx-image-selection-overlay')!;
    expect(overlay.getAttribute('data-drawing-node-id')).toBe(editor.getSelectedImage()!.id);
    expect(overlay.querySelector('[role="group"]')?.getAttribute('aria-label')).toBe(
      'Selected image'
    );
    expect(overlay.querySelectorAll('.docx-image-selection-overlay__handle')).toHaveLength(8);
    fixture.destroy();
  });
});
