// Copy and paste inside the editor: the paragraph mark travels only when the selection
// crosses it. A selection that ends at the end of a paragraph's text does not hold the mark.

import { ChangeDetectionStrategy, Component, signal, viewChild } from '@angular/core';
import { TestBed } from '@angular/core/testing';
import type { DocxEditorInstance } from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { docx, paragraph } from '../testing/docx';
import { configureZoneless, engineOf, settle } from '../testing/harness';
import { DocxEditorComponent } from './docx-editor.component';

const SOURCE = docx(paragraph('hello world') + paragraph('one two'));

@Component({
  selector: 'spec-clipboard-round-trip-host',
  imports: [DocxEditorComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor [document]="bytes()" />`,
})
class ClipboardHost {
  readonly bytes = signal<Uint8Array>(SOURCE);
  readonly packaged = viewChild.required(DocxEditorComponent);
  editor(): DocxEditorInstance {
    return engineOf(this.packaged().getEditor());
  }
}

async function mount() {
  const fixture = TestBed.createComponent(ClipboardHost);
  const element = fixture.nativeElement as HTMLElement;
  document.body.append(element);
  await settle(fixture);
  const editor = fixture.componentInstance.editor();
  // The engine listens for copy and paste on its pages layer.
  const pages = element.querySelector<HTMLElement>('.docx-pages')!;
  return { fixture, editor, pages };
}

/** jsdom has no DataTransfer: one shared store carries the copy into the paste. */
function clipboard() {
  const store = new Map<string, string>();
  return {
    setData: (type: string, value: string) => void store.set(type, value),
    getData: (type: string) => store.get(type) ?? '',
    get types() {
      return [...store.keys()];
    },
    items: [],
    files: [],
  };
}

function dispatch(target: Element, type: 'copy' | 'paste', data: ReturnType<typeof clipboard>) {
  const event = new Event(type, { bubbles: true, cancelable: true }) as ClipboardEvent;
  Object.defineProperty(event, 'clipboardData', { value: data });
  target.dispatchEvent(event);
  return event;
}

describe('copy and paste inside the editor', () => {
  beforeEach(() => configureZoneless());
  afterEach(() => document.body.replaceChildren());

  test('a word copied at the end of a line pastes without a paragraph break', async () => {
    const { fixture, editor, pages } = await mount();
    const surface = editor.surface!;
    const [first, second] = surface.session.paragraphIds();
    surface.setSelection({
      anchor: { paragraphId: first!, offset: 6 },
      head: { paragraphId: first!, offset: 11 },
    });
    const data = clipboard();
    expect(dispatch(pages, 'copy', data).defaultPrevented).toBe(true);
    expect(data.getData('text/plain')).toBe('world');

    surface.setSelection({
      anchor: { paragraphId: second!, offset: 4 },
      head: { paragraphId: second!, offset: 4 },
    });
    dispatch(pages, 'paste', data);
    await settle(fixture);

    expect(surface.session.paragraphIds()).toHaveLength(2);
    expect(surface.session.bodyText()).toContain('one worldtwo');
    expect(surface.session.bodyText()).not.toContain('world\ntwo');
  });

  test('a selection that crosses the paragraph mark pastes with the break', async () => {
    const { fixture, editor, pages } = await mount();
    const surface = editor.surface!;
    const [first, second] = surface.session.paragraphIds();
    surface.setSelection({
      anchor: { paragraphId: first!, offset: 6 },
      head: { paragraphId: second!, offset: 0 },
    });
    const data = clipboard();
    dispatch(pages, 'copy', data);

    surface.setSelection({
      anchor: { paragraphId: second!, offset: 4 },
      head: { paragraphId: second!, offset: 4 },
    });
    dispatch(pages, 'paste', data);
    await settle(fixture);

    expect(surface.session.paragraphIds()).toHaveLength(3);
  });
});
