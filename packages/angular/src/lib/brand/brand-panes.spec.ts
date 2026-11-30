// The brand in the other panes: the keywords pane finds placeholders in brand header and footer
// text, and the text block box style controls suggest the brand colors first.
import { ChangeDetectionStrategy, Component, signal } from '@angular/core';
import { TestBed, type ComponentFixture } from '@angular/core/testing';
import { blankDocumentBytes } from '@docx-editor.dev/core/editor';
import { afterEach, beforeEach, describe, expect, test } from 'vitest';
import { sampleBrand } from '../../testing/brand';
import { configureZoneless, settle } from '../../testing/harness';
import { DocxEditorComponent } from '../docx-editor.component';
import type { DocxEditorTextBlocksOptions } from '../text-blocks/text-blocks.component';
import type { DocxEditorBrandInput } from './brand-options';

const AURORA = sampleBrand('aurora', {
  colors: { primary: '1F3A5F', secondary: '7FB3D5', accents: ['F4D03F'] },
  footer: { lines: ['Paciente: {{ paciente }}'] },
});

@Component({
  selector: 'spec-brand-panes-host',
  imports: [DocxEditorComponent],
  changeDetection: ChangeDetectionStrategy.OnPush,
  template: `<docx-editor
    [document]="bytes"
    [brand]="brand()"
    [keywords]="{ defaultOpen: true }"
    [textBlocks]="textBlocks()"
  />`,
})
class BrandPanesHostComponent {
  readonly bytes = blankDocumentBytes();
  readonly brand = signal<DocxEditorBrandInput>(undefined);
  readonly textBlocks = signal<DocxEditorTextBlocksOptions | false>(false);
}

async function mount(
  setup: (host: BrandPanesHostComponent) => void
): Promise<{ fixture: ComponentFixture<BrandPanesHostComponent>; element: HTMLElement }> {
  const fixture = TestBed.createComponent(BrandPanesHostComponent);
  setup(fixture.componentInstance);
  document.body.append(fixture.nativeElement);
  await settle(fixture);
  await settle(fixture, 2);
  return { fixture, element: fixture.nativeElement };
}

beforeEach(() => configureZoneless());
afterEach(() => document.body.replaceChildren());

describe('the brand in other panes', () => {
  test('the keywords pane lists a placeholder of the brand footer', async () => {
    const { fixture, element } = await mount((host) => host.brand.set(AURORA));
    const keys = [...element.querySelectorAll<HTMLElement>('.docx-keywords__row')].map((row) =>
      row.getAttribute('data-keyword')
    );
    expect(keys).toContain('paciente');
    fixture.destroy();
  });

  test('the box style controls suggest the brand colors first', async () => {
    const { fixture, element } = await mount((host) => {
      host.brand.set(AURORA);
      host.textBlocks.set({
        blocks: [{ id: 'b1', name: 'Dados', text: 'Nome:' }],
        defaultOpen: true,
        textBoxStyleControls: true,
        defaultInsertMode: 'textbox',
      });
    });
    const list = element.querySelector<HTMLDataListElement>(
      'datalist[data-docx-text-blocks-style="colors"]'
    )!;
    const colors = [...list.querySelectorAll('option')].map((option) => option.value);
    expect(colors).toEqual(['#1f3a5f', '#7fb3d5', '#f4d03f', '#ffffff', '#000000']);
    const fill = element.querySelector<HTMLInputElement>(
      '[data-docx-text-blocks-style="fillColor"]'
    )!;
    expect(fill.getAttribute('list')).toBe(list.id);
    fixture.destroy();
  });

  test('without a brand, the suggestions are the default colors', async () => {
    const { fixture, element } = await mount((host) =>
      host.textBlocks.set({
        blocks: [{ id: 'b1', name: 'Dados', text: 'Nome:' }],
        defaultOpen: true,
        textBoxStyleControls: true,
        defaultInsertMode: 'textbox',
      })
    );
    const colors = [
      ...element.querySelectorAll('datalist[data-docx-text-blocks-style="colors"] option'),
    ].map((option) => (option as HTMLOptionElement).value);
    expect(colors).toEqual(['#ffffff', '#000000']);
    fixture.destroy();
  });
});
