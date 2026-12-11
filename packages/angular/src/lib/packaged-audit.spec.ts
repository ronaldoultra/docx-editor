// Task 10.5: the packaged-editor claims of the editor accessibility, the runtime audit (image
// paste and drag over the pages), and the renderer slots (the table toolbar after the selection
// leaves a table).

import { ChangeDetectionStrategy, Component, signal, viewChild } from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import type { Translations } from '@docx-editor.dev/core/i18n';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { docx, paragraph } from '../testing/docx';
import { configureZoneless, engineOf, settle } from '../testing/harness';
import { DocxEditorComponent } from './docx-editor.component';

const SOURCE = docx(paragraph('hello world'));
const TABLE_SOURCE = docx(
  paragraph('outside table') +
    '<w:tbl><w:tblGrid><w:gridCol w:w="3600"/></w:tblGrid>' +
    `<w:tr><w:tc>${paragraph('inside table')}</w:tc></w:tr></w:tbl>`
);

@Component({
  selector: 'spec-packaged-audit-host',
  imports: [DocxEditorComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor [document]="bytes()" [i18n]="i18n()" />`,
})
class PackagedHost {
  readonly bytes = signal<Uint8Array>(SOURCE);
  readonly i18n = signal<Translations | undefined>(undefined);
  readonly packaged = viewChild.required(DocxEditorComponent);
  editor(): DocxEditorInstance {
    return engineOf(this.packaged().getEditor());
  }
}

async function mount(setup: (host: PackagedHost) => void = () => {}) {
  const fixture: ComponentFixture<PackagedHost> = TestBed.createComponent(PackagedHost);
  setup(fixture.componentInstance);
  const element = fixture.nativeElement as HTMLElement;
  document.body.append(element);
  await settle(fixture);
  return { fixture, host: fixture.componentInstance, element };
}

function press(target: Element, key: string): void {
  target.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true }));
}

const pngFile = () => new File([new Uint8Array([137, 80, 78, 71])], 'x.png', { type: 'image/png' });

describe('<docx-editor> accessibility and pointer audit', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('packaged controls and document navigation expose native keyboard semantics', async () => {
    const { fixture, host, element } = await mount();
    const viewport = element.querySelector<HTMLElement>('[data-testid="docx-editor-scroll"]')!;
    expect(viewport.getAttribute('role')).toBe('region');
    expect(viewport.getAttribute('aria-label')).toBe('Document pages');
    viewport.focus();
    expect(document.activeElement).toBe(viewport);
    expect(viewport.tabIndex).toBe(0);
    const pages = element.querySelector<HTMLElement>('.docx-pages')!;
    expect(pages.getAttribute('aria-label')).toBe('Document content');
    const controls = element.querySelector<HTMLElement>('[data-testid="docx-toolbar"]')!;
    expect(controls.tagName).toBe('FIELDSET');
    expect(controls.getAttribute('role')).toBeNull();
    expect(controls.getAttribute('aria-label')).toBe('Formatting controls');

    // The rulers start hidden.
    host.editor().exec({ type: 'toggleRulers' });
    await settle(fixture);
    const top = element.querySelector<HTMLElement>('.docx-ruler-marker-topMargin')!;
    expect(top.closest('[aria-hidden="true"]')).toBeNull();
    top.focus();
    expect(document.activeElement).toBe(top);
    const before = Number(top.getAttribute('aria-valuenow'));
    press(top, 'ArrowUp');
    await settle(fixture);
    expect(Number(top.getAttribute('aria-valuenow'))).toBe(before + 180);
    host.editor().exec({ type: 'undo' });
    await settle(fixture);
    expect(Number(top.getAttribute('aria-valuenow'))).toBe(before);

    host.i18n.set({
      editor: { documentContent: 'Treść dokumentu', documentViewport: 'Strony dokumentu' },
      formattingBar: { label: 'Formatowanie' },
      ruler: { topMargin: 'Górny margines' },
    });
    await settle(fixture);
    expect(pages.getAttribute('aria-label')).toBe('Treść dokumentu');
    expect(viewport.getAttribute('aria-label')).toBe('Strony dokumentu');
    expect(controls.getAttribute('aria-label')).toBe('Formatowanie');
    expect(top.getAttribute('aria-label')).toBe('Górny margines');
  });

  test('the content prevents the default paste when the clipboard carries an image', async () => {
    const { element } = await mount();
    const surface = element.querySelector<HTMLElement>('.docx-paginated-surface')!;
    const file = pngFile();
    const item = { kind: 'file', type: 'image/png', getAsFile: () => file };
    const event = new Event('paste', { bubbles: true, cancelable: true }) as ClipboardEvent;
    Object.defineProperty(event, 'clipboardData', { value: { files: [file], items: [item] } });
    surface.dispatchEvent(event);
    expect(event.defaultPrevented).toBe(true);
  });

  test('an image drag over a page position is accepted, and a miss is refused', async () => {
    const { host, element } = await mount();
    const editor = host.editor();
    editor.setZoom(1);
    const pages = element.querySelector<HTMLElement>('.docx-pages')!;
    pages.getBoundingClientRect = () => new DOMRect(100, 50, 1000, 1000);
    // jsdom has no DataTransfer: give the engine the members that it reads.
    const file = pngFile();
    const data = {
      types: ['Files'],
      items: [{ kind: 'file', type: 'image/png', getAsFile: () => file }],
      files: [file],
      dropEffect: 'none',
    };
    const clientX = 100 + (77 * 4) / 3;
    const clientY = 50 + (77 * 4) / 3;
    expect(editor.positionAtPoint(clientX, clientY)).not.toBeNull();
    const selection = editor.surface!.state().selection;
    const drag = (x: number, y: number) => {
      const event = new MouseEvent('dragover', {
        bubbles: true,
        cancelable: true,
        clientX: x,
        clientY: y,
      });
      Object.defineProperty(event, 'dataTransfer', { value: data });
      pages.dispatchEvent(event);
      return event;
    };
    expect(drag(clientX, clientY).defaultPrevented).toBe(true);
    expect(data.dropEffect).toBe('copy');
    expect(drag(0, 0).defaultPrevented).toBe(true);
    expect(data.dropEffect).toBe('none');
    expect(editor.surface!.state().selection).toEqual(selection);
  });

  test('the table toolbar keeps its menus after the selection leaves a table and returns', async () => {
    const { fixture, host, element } = await mount((h) => h.bytes.set(TABLE_SOURCE));
    const editor = host.editor();
    const [outside, inside] = editor.surface!.session.paragraphIds();
    const caretIn = async (paragraphId: string) => {
      const at = { paragraphId, offset: 0 };
      editor.surface!.setSelection({ anchor: at, head: at });
      await settle(fixture);
    };
    const triggers = () =>
      ['table.borderTarget', 'table.borderStyle', 'table.borderWidth'].map((slot) =>
        element.querySelector(
          `[data-slot="${slot}"][aria-haspopup], [data-slot="${slot}"] [aria-haspopup]`
        )
      );
    await caretIn(inside!);
    expect(triggers().every((trigger) => trigger !== null)).toBe(true);
    await caretIn(outside!);
    expect(triggers().every((trigger) => trigger === null)).toBe(true);
    await caretIn(inside!);
    expect(triggers().every((trigger) => trigger !== null)).toBe(true);
  });
});
